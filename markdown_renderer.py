from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote
import re
from typing import Mapping, NamedTuple, Tuple

from html_to_markdown import has_outlook_reply_separator, html_to_markdown
from subject_grouper import MailLike


class _SeenBody(NamedTuple):
    original: str
    normalized: str


@dataclass(frozen=True)
class AttachmentLink:
    path: str
    display_name: str
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


@dataclass(frozen=True)
class GroupedMail:
    group_key: str
    subject: str
    mails: Tuple[MailLike, ...]


def _tzinfo_for_mode(mode: str):
    if mode == "utc":
        return timezone.utc
    return datetime.now().astimezone().tzinfo or timezone.utc


def _format_ts(ts: int, *, timezone_mode: str) -> str:
    tz = _tzinfo_for_mode(timezone_mode)
    return datetime.fromtimestamp(ts, tz=tz).isoformat()


_ORIGINAL_MESSAGE_LINE_RE = re.compile(
    r"^(?:\d+\s+)?-{2,}\s*(original message|原始邮件)\s*-{2,}.*$", re.IGNORECASE
)
_ON_WROTE_RE = re.compile(r"^(on\s+.+\s+wrote:|在\s*.+\s*写道[:：])\s*$", re.IGNORECASE)
_REPLY_HEADER_FIELD_RE = re.compile(
    r"^(?:\d+\s+)?(from|sent|to|cc|subject|date|importance|发件人|发送时间|收件人|抄送|主题|日期|重要性)\s*[:：]\s*",
    re.IGNORECASE,
)
_REPLY_DATE_FIELD_RE = re.compile(r"^(?:\d+\s+)?(sent|date|发送时间|日期)\s*[:：]\s*", re.IGNORECASE)
_MESSAGE_ID_LINE_RE = re.compile(r"^\s*(?:\d+\s+)?message-id\s*[:：]\s*<?([^>\s]+)>?\s*$", re.IGNORECASE)
_LOOSE_HISTORY_START_RE = re.compile(r"^(?:\d+\s+)?(from|importance|收件人|重要性)\s*[:：]\s*", re.IGNORECASE)
_MIN_NON_EMPTY_LINES_FOR_TRIM = 1
_MIN_REMAINING_NON_EMPTY_LINES = 1


def _normalize_body_text(body_text: str) -> str:

    stripped_lines = [line.rstrip() for line in body_text.splitlines()]
    compacted: list[str] = []
    previous_blank = True

    for line in stripped_lines:
        if not line.strip():
            if not previous_blank:
                compacted.append("")
            previous_blank = True
            continue

        compacted.append(line)
        previous_blank = False

    return "\n".join(compacted).strip()


def _normalize_for_comparison(text: str) -> str:
    normalized = text.lower()
    normalized = re.sub(r"[^\w\s]", "", normalized)
    normalized = re.sub(r"\s+", " ", normalized)
    return normalized.strip()


def _normalized_non_empty_lines(text: str) -> tuple[str, ...]:
    return tuple(
        normalized
        for line in text.splitlines()
        if (normalized := _normalize_for_comparison(line))
    )




def _normalize_inline_key(value: str | None) -> str | None:
    if not value:
        return None
    normalized = value.strip().strip("<>")
    if normalized.lower().startswith("cid:"):
        normalized = normalized[4:]
    normalized = normalized.strip().lower()
    return normalized or None


def _inline_image_lookup(links: tuple[AttachmentLink, ...]) -> dict[str, str]:
    lookup: dict[str, str] = {}
    path_name_candidates: dict[str, set[str]] = {}
    display_name_candidates: dict[str, set[str]] = {}

    for link in links:
        if not link.is_inline:
            continue
        for candidate in (link.content_id, link.content_location):
            normalized = _normalize_inline_key(candidate)
            if normalized and normalized not in lookup:
                lookup[normalized] = link.path

        normalized_name = link.display_name.strip().lower()
        if normalized_name:
            display_name_candidates.setdefault(normalized_name, set()).add(link.path)

        normalized_path_name = Path(link.path).name.strip().lower()
        if normalized_path_name:
            path_name_candidates.setdefault(normalized_path_name, set()).add(link.path)

    for normalized_name, candidate_paths in display_name_candidates.items():
        if len(candidate_paths) == 1 and normalized_name not in lookup:
            lookup[normalized_name] = next(iter(candidate_paths))

    for normalized_path_name, candidate_paths in path_name_candidates.items():
        if len(candidate_paths) == 1 and normalized_path_name not in lookup:
            lookup[normalized_path_name] = next(iter(candidate_paths))

    return lookup


def _inline_reference_keys(content_id: str | None, content_location: str | None) -> tuple[str, ...]:
    keys: list[str] = []
    for candidate in (content_id, content_location):
        normalized = _normalize_inline_key(candidate)
        if normalized:
            keys.append(normalized)
    return tuple(keys)


def _has_inline_reference(content_id: str | None, content_location: str | None, is_inline: bool) -> bool:
    return is_inline and bool(_inline_reference_keys(content_id, content_location))


def _message_id_display(message_id: str) -> str:
    normalized = _normalize_message_id(message_id)
    if not normalized:
        return message_id.strip()
    return f"<{normalized}>"


def _message_id_in_line(line: str) -> str | None:
    matched = _MESSAGE_ID_LINE_RE.search(line)
    if not matched:
        return None
    return _normalize_message_id(matched.group(1))


def _find_duplicate_content_start(body: str, seen_bodies: set[str]) -> int | None:
    lines = body.splitlines()
    if not lines:
        return None

    best_idx: int | None = None
    best_length = 0

    for start_idx in range(len(lines)):
        normalized_remaining = _normalize_for_comparison("\n".join(lines[start_idx:]))
        if not normalized_remaining or len(normalized_remaining) <= 50:
            continue

        for seen in seen_bodies:
            normalized_seen = _normalize_for_comparison(seen)
            if not normalized_seen or len(normalized_seen) <= 50:
                continue
            if normalized_seen not in normalized_remaining:
                continue
            if len(normalized_seen) > best_length:
                best_idx = start_idx
                best_length = len(normalized_seen)

    return best_idx


def _strip_duplicate_content(
    body: str,
    normalized_body: str,
    seen_bodies: tuple[_SeenBody, ...],
    current_message_id: str,
    other_message_ids: set[str],
) -> str:
    if not body or not normalized_body or len(normalized_body) <= 50 or not seen_bodies:
        return body

    lines = body.splitlines()
    message_id_to_keep: str | None = None
    normalized_lines = tuple(_normalize_for_comparison(line) for line in lines)

    for start_idx in range(len(lines)):
        normalized_remaining = " ".join(part for part in normalized_lines[start_idx:] if part).strip()
        if len(normalized_remaining) <= 50:
            continue

        matched_message_id = _message_id_in_line(lines[start_idx])
        if matched_message_id:
            message_id_to_keep = matched_message_id

        for seen in seen_bodies:
            if len(seen.normalized) <= 50:
                continue
            if seen.normalized not in normalized_remaining:
                continue

            prefix = lines[:start_idx]
            if len([line for line in prefix if line.strip()]) < 1:
                return body

            if message_id_to_keep and message_id_to_keep != current_message_id:
                prefix = [*prefix, f"Message-ID: {_message_id_display(message_id_to_keep)}"]
            elif current_message_id and other_message_ids:
                history_message_id = next(iter(sorted(other_message_ids)))
                prefix = [*prefix, f"Message-ID: {_message_id_display(history_message_id)}"]

            return "\n".join(prefix).strip()

    return body


def _non_empty_line_count(lines: list[str]) -> int:
    return sum(1 for line in lines if line.strip())


def _strip_quote_marker(line: str) -> str:
    stripped = line.strip()
    if not stripped.startswith(">"):
        return stripped
    return stripped.lstrip(">")


def _is_reply_header_line(line: str) -> bool:
    stripped = _strip_quote_marker(line).strip()
    if _REPLY_HEADER_FIELD_RE.match(stripped):
        return True
    # Do NOT recursively call continuation here without context, it causes issues
    return False


def _is_reply_date_line(line: str) -> bool:
    stripped = _strip_quote_marker(line).strip()
    return bool(_REPLY_DATE_FIELD_RE.match(stripped))


def _normalize_message_id(message_id: str) -> str:
    return message_id.strip().strip("<>").lower()


def _embedded_message_id_from_line(line: str) -> str | None:
    matched = _MESSAGE_ID_LINE_RE.match(_strip_quote_marker(line).strip())
    if not matched:
        return None
    return _normalize_message_id(matched.group(1))


def _is_loose_history_start_line(line: str) -> bool:
    stripped = _strip_quote_marker(line).strip()
    if not stripped:
        return False
    if _LOOSE_HISTORY_START_RE.match(stripped):
        return True
    # Relaxed: if it has leading numbers and matches a field
    if re.match(r"^\d+\s+", stripped):
        after_num = re.sub(r"^\d+\s+", "", stripped)
        if _LOOSE_HISTORY_START_RE.match(after_num):
            return True
        # ALSO check if it matches ANY header field if it has numbers
        if _REPLY_HEADER_FIELD_RE.match(after_num):
            return True
    return False


def _has_loose_history_context(lines: list[str], idx: int, line: str) -> bool:
    if line.lstrip().startswith(">"):
        return True
    if idx == 0:
        return False
    # If it has leading numbers, we treat it as history context
    # if it's followed by another header field
    stripped = line.strip()
    if re.match(r"^\d+\s+", stripped):
        # Check if the part after numbers is a header field
        after_num = re.sub(r"^\d+\s+", "", stripped)
        if _REPLY_HEADER_FIELD_RE.match(after_num):
             return True

    # Check next line too
    if idx + 1 < len(lines):
        next_line = lines[idx+1].strip()
        # Also check next line with numbers removed
        next_stripped = _strip_quote_marker(next_line).strip()
        if re.match(r"^\d+\s+", next_stripped):
             next_stripped = re.sub(r"^\d+\s+", "", next_stripped)

        if _is_reply_header_line(next_stripped) or _is_reply_date_line(next_stripped) or _REPLY_HEADER_FIELD_RE.match(next_stripped):
            return True

    return not lines[idx - 1].strip()


def _has_embedded_message_id_context(lines: list[str], idx: int, line: str) -> bool:
    if line.lstrip().startswith(">"):
        return True

    window_start = max(0, idx - 2)
    window_end = min(len(lines), idx + 3)
    for probe_idx in range(window_start, window_end):
        if probe_idx == idx:
            continue
        if _is_reply_header_line(lines[probe_idx]):
            return True

    return False


def _reply_header_block_start(lines: list[str]) -> int | None:
    for idx in range(len(lines)):
        matched = 0
        has_date_field = False
        has_sender_field = False
        has_recipient_or_subject = False

        # If line starts with numbers, we'll be more aggressive
        line_content = _strip_quote_marker(lines[idx]).strip()
        line_has_numbers = bool(re.match(r"^\d+\s+", line_content))

        for probe_idx in range(idx, min(idx + 10, len(lines))):
            probe = lines[probe_idx]
            probe_stripped = probe.strip()
            if not probe_stripped:
                if matched > 0:
                     continue
                break

            probe_content = _strip_quote_marker(probe).strip()
            is_header = False

            if _MESSAGE_ID_LINE_RE.match(probe_content):
                is_header = True
            elif _REPLY_DATE_FIELD_RE.match(probe_content):
                is_header = True
                has_date_field = True
            else:
                header_match = re.match(r"^(?:\d+\s+)?(from|to|cc|subject|importance|发件人|收件人|抄送|主题|日期|重要性)\s*[:：]\s*(.*)$", probe_content, re.IGNORECASE)
                if header_match:
                    is_header = True
                    field = header_match.group(1).lower()
                    if field in ("from", "发件人"):
                        has_sender_field = True
                    elif field in ("to", "subject", "收件人", "主题"):
                        has_recipient_or_subject = True
                # RELAXED: also check if it matches loose fields directly
                elif _LOOSE_HISTORY_START_RE.match(probe_content):
                     is_header = True

            if is_header:
                matched += 1
            else:
                if matched > 0:
                    previous_line = lines[probe_idx - 1]
                    if _is_header_continuation_line(probe, previous_line):
                         continue
                break

        if matched >= 2 and has_sender_field and (has_date_field or has_recipient_or_subject):
            return idx

        # LOOSE FALLBACK for numbered lines: if first line is FROM, and we found ANY other header
        if matched >= 2 and line_has_numbers:
             if re.match(r"^\d+\s+(from|发件人)", line_content, re.IGNORECASE):
                 return idx

    return None


def _find_reply_history_start(lines: list[str], existing_message_ids: set[str]) -> int | None:
    header_block = _reply_header_block_start(lines)

    for idx, line in enumerate(lines):
        stripped = line.strip()
        if _ORIGINAL_MESSAGE_LINE_RE.match(stripped):
            return idx
        if _ON_WROTE_RE.match(stripped):
            return idx
        embedded_message_id = _embedded_message_id_from_line(line)
        if (
            embedded_message_id
            and embedded_message_id in existing_message_ids
            and _has_embedded_message_id_context(lines, idx, line)
        ):
            return idx
        if header_block is not None and idx == header_block:
            return idx
        if _is_loose_history_start_line(line) and _has_loose_history_context(lines, idx, line):
            # Check if this loose history line is part of a larger block.
            # If it is, we prefer the block start which we already handled above.
            # If it's just a single line, we only return it if no block was found.
            if header_block is None or idx < header_block:
                return idx

    return None


def _strip_reply_history(body: str, existing_message_ids: set[str]) -> str:
    lines = body.splitlines()
    if not lines:
        return body

    cutoff = _find_reply_history_start(lines, existing_message_ids)
    if cutoff is None:
        return body

    prefix = lines[:cutoff]
    if _non_empty_line_count(prefix) < _MIN_NON_EMPTY_LINES_FOR_TRIM:
        return body

    candidate = "\n".join(prefix).strip()
    if _non_empty_line_count(candidate.splitlines()) < _MIN_REMAINING_NON_EMPTY_LINES:
        return body

    return candidate


def _trim_reply_history_lines(body: str, other_message_ids: set[str], other_bodies: tuple[str, ...] = ()) -> str:
    if not other_message_ids:
        return body

    lines = body.splitlines()
    if not lines:
        return body

    def is_history_start(idx: int) -> bool:
        line = lines[idx]
        stripped = line.strip()
        if _ORIGINAL_MESSAGE_LINE_RE.match(stripped):
            return True
        if _ON_WROTE_RE.match(stripped):
            return True
        embedded_message_id = _embedded_message_id_from_line(line)
        if embedded_message_id and _has_embedded_message_id_context(lines, idx, line):
            return True
        if _reply_header_block_start(lines[idx:]) == 0:
            return True
        if _is_loose_history_start_line(line) and _has_loose_history_context(lines, idx, line):
            return True
        return False

    def is_history_structure(idx: int) -> bool:
        line = lines[idx]
        stripped = line.strip()
        return bool(
            stripped
            and (
                stripped.startswith(">")
                or _ORIGINAL_MESSAGE_LINE_RE.match(stripped)
                or _ON_WROTE_RE.match(stripped)
                or _is_reply_header_line(line)
                or _is_loose_history_start_line(line)
                or _embedded_message_id_from_line(line)
            )
        )

    kept: list[str] = []
    idx = 0

    while idx < len(lines):
        if not is_history_start(idx):
            kept.append(lines[idx])
            idx += 1
            continue

        if _non_empty_line_count(kept) < _MIN_NON_EMPTY_LINES_FOR_TRIM:
            return body

        skip_end = len(lines)
        resume_with_blank = False

        for probe in range(idx, len(lines)):
            if lines[probe].strip():
                continue

            next_non_empty = probe + 1
            while next_non_empty < len(lines) and not lines[next_non_empty].strip():
                next_non_empty += 1

            if next_non_empty >= len(lines):
                break

            if is_history_structure(next_non_empty):
                continue

            skip_end = next_non_empty
            resume_with_blank = True
            break

        history_block = "\n".join(lines[idx:skip_end]).strip()
        history_message_id = next(
            (
                embedded
                for probe in range(idx, skip_end)
                if (embedded := _embedded_message_id_from_line(lines[probe]))
            ),
            None,
        )
        if not history_message_id and not _history_block_matches_other_body(history_block, other_bodies):
            kept.extend(lines[idx:skip_end])
            idx = skip_end
            continue

        if history_message_id and (not kept or kept[-1] != f"Message-ID: {_message_id_display(history_message_id)}"):
            kept.append(f"Message-ID: {_message_id_display(history_message_id)}")
        if resume_with_blank and kept and kept[-1].strip():
            kept.append("")
        idx = skip_end

    candidate = "\n".join(kept).strip()
    if _non_empty_line_count(candidate.splitlines()) < _MIN_REMAINING_NON_EMPTY_LINES:
        return body

    return candidate





def _extract_reply_date_value(line: str) -> str | None:
    stripped = _strip_quote_marker(line).strip()
    matched = re.match(r"^(?:\d+\s+)?(sent|date|发送时间|日期)\s*[:：]\s*(.*)$", stripped, re.IGNORECASE)
    if not matched:
        return None
    value = matched.group(2).strip()
    return value or None


def _parse_embedded_sent_ts(value: str, *, timezone_mode: str) -> int | None:
    normalized = " ".join(value.split())
    tz = _tzinfo_for_mode(timezone_mode)
    for pattern in ("%Y年%m月%d日 %H:%M", "%A, %B %d, %Y %I:%M %p"):
        try:
            parsed = datetime.strptime(normalized, pattern)
        except ValueError:
            continue
        return int(parsed.replace(tzinfo=tz).timestamp())
    return None


def _parse_embedded_header(line: str) -> tuple[str, str] | None:
    stripped = _strip_quote_marker(line).strip()
    matched = re.match(
        r"^(?:\d+\s+)?(from|to|cc|subject|importance|发件人|收件人|抄送|主题|重要性)\s*[:：]\s*(.*)$",
        stripped,
        re.IGNORECASE,
    )
    if not matched:
        return None

    field = matched.group(1).lower()
    canonical_field = {
        "发件人": "from",
        "收件人": "to",
        "抄送": "cc",
        "主题": "subject",
        "重要性": "importance",
    }.get(field, field)
    return canonical_field, matched.group(2).strip()


def _parse_recipients(value: str) -> tuple[str, ...]:
    stripped_value = value.strip()
    if not stripped_value:
        return ()

    recipients: list[str] = []
    current: list[str] = []
    in_quotes = False
    angle_depth = 0

    for char in stripped_value:
        if char == '"':
            in_quotes = not in_quotes
            current.append(char)
            continue
        if char == "<" and not in_quotes:
            angle_depth += 1
            current.append(char)
            continue
        if char == ">" and not in_quotes and angle_depth > 0:
            angle_depth -= 1
            current.append(char)
            continue
        if char == ";" and not in_quotes and angle_depth == 0:
            part = "".join(current).strip()
            if part:
                recipients.append(part)
            current = []
            continue
        current.append(char)

    final_part = "".join(current).strip()
    if final_part:
        recipients.append(final_part)

    return tuple(recipients)


def _contains_rendered_markdown_image(body: str) -> bool:
    return bool(re.search(r"!\[[^\]]*\]\([^\)]+\)", body))


def _rendered_html_has_non_image_content(body: str) -> bool:
    without_linked_images = re.sub(r"\[\s*!\[[^\]]*\]\([^\)]+\)\s*\]\([^\)]+\)", "", body)
    without_images = re.sub(r"!\[[^\]]*\]\([^\)]+\)", "", without_linked_images)
    return bool(without_images.strip())


def _html_has_resolved_inline_image(mail: MailLike, links: tuple[AttachmentLink, ...], html_body: str) -> bool:
    if not _contains_rendered_markdown_image(html_body):
        return False
    resolved_inline_keys = set(_inline_image_lookup(links))
    html_inline_keys = _inline_reference_keys_from_html(mail.body_html)
    if resolved_inline_keys and any(key in resolved_inline_keys for key in html_inline_keys):
        return True
    return "[inline image:" not in html_body


def _should_prefer_html(mail: MailLike, links: tuple[AttachmentLink, ...] = (), html_body: str = "") -> bool:
    lowered_html = mail.body_html.lower()
    if "<table" in lowered_html or has_outlook_reply_separator(mail.body_html):
        return True
    rendered_html = html_body or (html_to_markdown(mail.body_html, image_links_by_source=_inline_image_lookup(links)) if mail.body_html else "")
    return _html_has_resolved_inline_image(mail, links, rendered_html) and _rendered_html_has_non_image_content(rendered_html)


def _inline_reference_keys_from_html(body_html: str) -> tuple[str, ...]:
    matches = re.findall(r"<img\b[^>]*\bsrc\s*=\s*(['\"])(.*?)\1", body_html, flags=re.IGNORECASE | re.DOTALL)
    keys: list[str] = []
    for _, value in matches:
        normalized = _normalize_inline_key(value)
        if normalized:
            keys.append(normalized)
    return tuple(keys)


def _history_block_matches_other_body(history_block: str, other_bodies: tuple[str, ...]) -> bool:
    normalized_history = _normalize_for_comparison(history_block)
    if not normalized_history:
        return False

    for other_body in other_bodies:
        normalized_other_body = _normalize_for_comparison(other_body)
        if normalized_other_body and normalized_other_body in normalized_history:
            return True

    return False


def _rendered_inline_keys_from_body(body: str, links: tuple[AttachmentLink, ...]) -> tuple[str, ...]:
    rendered_keys: list[str] = []
    for link in links:
        if not link.is_inline:
            continue
        encoded_path = _encode_markdown_link_path(link.path)
        if f"]({encoded_path})" not in body:
            continue
        rendered_keys.extend(_inline_reference_keys(link.content_id, link.content_location))
    seen: set[str] = set()
    ordered: list[str] = []
    for key in rendered_keys:
        if key in seen:
            continue
        seen.add(key)
        ordered.append(key)
    return tuple(ordered)


def _choose_body(mail: MailLike, links: tuple[AttachmentLink, ...] = ()) -> str:
    body, _ = _selected_body(mail, links)
    return body


def _selected_body(mail: MailLike, links: tuple[AttachmentLink, ...] = ()) -> tuple[str, tuple[str, ...]]:
    plain = _normalize_body_text(mail.body_text) if mail.body_text else ""
    html_converted = html_to_markdown(mail.body_html, image_links_by_source=_inline_image_lookup(links)) if mail.body_html else ""

    if plain and not _should_prefer_html(mail, links, html_converted):
        return plain, _rendered_inline_keys_from_body(plain, links)
    if html_converted and (_should_prefer_html(mail, links, html_converted) or not plain):
        return html_converted, _rendered_inline_keys_from_body(html_converted, links)
    return plain, _rendered_inline_keys_from_body(plain, links)


def _single_mail_segment(mail: MailLike, body: str) -> tuple[MailLike, ...]:
    return (
        MailLike(
            message_id=mail.message_id,
            subject=mail.subject,
            sender=mail.sender,
            recipients=mail.recipients,
            sent_ts=mail.sent_ts,
            cc_recipients=mail.cc_recipients,
            attachments=mail.attachments,
            body_text=body,
            body_html="",
        ),
    )


def _segment_header_field_count(segment_lines: list[str]) -> int:
    field_count = 0
    previous_line = ""

    for line in segment_lines:
        stripped = _strip_quote_marker(line).strip()
        if not stripped:
            if field_count > 0:
                previous_line = line
                continue
            continue

        if field_count > 0 and _is_header_continuation_line(line, previous_line):
            previous_line = line
            continue

        if _embedded_message_id_from_line(line):
            field_count += 1
            previous_line = line
            continue

        if _is_reply_header_line(line):
            field_count += 1
            previous_line = line
            continue

        if _is_reply_date_line(line):
            field_count += 1
            previous_line = line
            continue

        if field_count > 0:
            break
        return 0

    return field_count


def _has_embedded_strong_split_headers(segment_lines: list[str]) -> bool:
    return _segment_header_field_count(segment_lines) >= 3


def _has_embedded_loose_split_headers(segment_lines: list[str]) -> bool:
    normalized = [_strip_quote_marker(line).strip() for line in segment_lines]
    has_from = any(
        re.match(r"^(?:\d+\s+)?(from|发件人)\s*[:：]\s*", line, re.IGNORECASE)
        for line in normalized
    )
    has_message_id = any(_embedded_message_id_from_line(line) for line in segment_lines)
    return has_message_id or has_from


def _is_header_continuation_line(line: str, previous_line: str) -> bool:
    stripped = line.strip()
    if not stripped:
        return False
    if _parse_embedded_header(line) is not None:
        return False
    if _embedded_message_id_from_line(line):
        return False
    if _is_reply_date_line(line):
        return False

    # If it looks like a wrapped line (starts with whitespace)
    if line.startswith(" ") or line.startswith("\t"):
        return True

    if previous_line:
        previous_is_date = _is_reply_date_line(previous_line)
        if previous_is_date:
            # Date continuation
            return bool(re.match(r"^[\s\d:.,/\-年月日APMapm]+$", stripped))

    # Pattern for loose headers that might have leading numbers
    # We MUST check against the field regexes directly to be safe
    # If the line (even with leading numbers) matches a header field, it is NOT a continuation
    if _REPLY_HEADER_FIELD_RE.match(stripped):
        return False

    return False


def _split_embedded_mail_segments(
    mail: MailLike,
    chosen_body: str | None = None,
    *,
    timezone_mode: str = "local",
) -> tuple[MailLike, ...]:
    resolved_body = chosen_body if chosen_body is not None else _choose_body(mail)
    if not resolved_body:
        return _single_mail_segment(mail, "")

    lines = resolved_body.splitlines()
    has_explicit_separator = any(_ORIGINAL_MESSAGE_LINE_RE.match(line.strip()) for line in lines)
    raw_segments: list[list[str]] = []
    current: list[str] = []

    for line_idx, line in enumerate(lines):
        stripped = line.strip()
        if _ORIGINAL_MESSAGE_LINE_RE.match(stripped):
            if _non_empty_line_count(current) > 0:
                raw_segments.append(current)
            current = []
            separator_match = re.match(r"^(?:\d+\s+)?-{2,}\s*(?:original message|原始邮件)\s*-{2,}\s*(.*)$", stripped, re.IGNORECASE)
            remaining = separator_match.group(1).strip() if separator_match else ""
            if remaining:
                current.append(remaining)
            continue

        # If no separator, check if it's a strong header block starting at this line
        if not has_explicit_separator and line_idx > 0 and not line.lstrip().startswith(">"):
            block_idx = _reply_header_block_start(lines[line_idx:])
            # RELAXED: also check for loose history start if it has context
            is_loose = _is_loose_history_start_line(line)
            has_context = _has_loose_history_context(lines, line_idx, line)
            if block_idx == 0 or (is_loose and has_context):
                if _non_empty_line_count(current) > 0:
                    raw_segments.append(current)
                    current = []
                elif raw_segments and block_idx == 0:
                    # If we just started a segment but found another block immediately,
                    # it might be multiple headers.
                    pass

        current.append(line)

    if _non_empty_line_count(current) > 0:
        raw_segments.append(current)

    if len(raw_segments) <= 1 and not has_explicit_separator:
        # Fallback: try splitting by the first reply header block if no separator was found
        # IMPORTANT: search full lines, not lines[idx:]
        header_idx = _reply_header_block_start(lines)
        if header_idx is None:
            # Try loose history start if it has context
            for idx, line in enumerate(lines):
                if _is_loose_history_start_line(line) and _has_loose_history_context(lines, idx, line):
                    header_idx = idx
                    break

        if header_idx is not None and header_idx > 0:
            if _non_empty_line_count(lines[:header_idx]) > 0:
                raw_segments = [lines[:header_idx], lines[header_idx:]]
            else:
                return _single_mail_segment(mail, resolved_body)
        else:
            return _single_mail_segment(mail, resolved_body)

    historical_segments = raw_segments[1:]
    split_is_strong = all(
        _has_embedded_strong_split_headers(segment_lines)
        for segment_lines in historical_segments
    )
    split_is_loose = all(
        _has_embedded_loose_split_headers(segment_lines)
        for segment_lines in historical_segments
    )
    if not split_is_strong and not split_is_loose:
        return _single_mail_segment(mail, resolved_body)

    expanded: list[MailLike] = [
        MailLike(
            message_id=mail.message_id,
            subject=mail.subject,
            sender=mail.sender,
            recipients=mail.recipients,
            sent_ts=mail.sent_ts,
            cc_recipients=mail.cc_recipients,
            attachments=mail.attachments,
            body_text="\n".join(raw_segments[0]).strip(),
            body_html="",
        )
    ]

    for index, segment_lines in enumerate(historical_segments, start=2):
        sender = mail.sender
        recipients = mail.recipients
        cc_recipients = mail.cc_recipients
        subject = mail.subject
        message_id = f"{mail.message_id}#history-{index - 1}"
        sent_ts = mail.sent_ts
        body_start = 0
        saw_header = False
        pending_date_parts: list[str] = []

        # Find where the actual body starts after the embedded headers
        for probe_idx, line in enumerate(segment_lines):
            stripped = _strip_quote_marker(line).strip()
            if not stripped:
                if saw_header:
                    # A blank line can appear inside header blocks (especially after date lines).
                    # Keep scanning if the next non-empty line is still a header-like line.
                    next_non_empty = probe_idx + 1
                    while next_non_empty < len(segment_lines) and not segment_lines[next_non_empty].strip():
                        next_non_empty += 1

                    if next_non_empty >= len(segment_lines):
                        body_start = next_non_empty
                        break

                    next_line = segment_lines[next_non_empty]
                    if (
                        _embedded_message_id_from_line(next_line)
                        or _parse_embedded_header(next_line) is not None
                        or _extract_reply_date_value(next_line) is not None
                        or _is_loose_history_start_line(next_line)
                    ):
                        continue

                    body_start = next_non_empty
                    break
                continue

            previous_line = segment_lines[probe_idx - 1] if probe_idx > 0 else ""
            if saw_header and _is_header_continuation_line(line, previous_line):
                if pending_date_parts:
                    pending_date_parts.append(stripped)
                continue

            if pending_date_parts:
                parsed_sent_ts = _parse_embedded_sent_ts(" ".join(pending_date_parts), timezone_mode=timezone_mode)
                if parsed_sent_ts is not None:
                    sent_ts = parsed_sent_ts
                pending_date_parts = []

            embedded_message_id = _embedded_message_id_from_line(line)
            if embedded_message_id:
                message_id = embedded_message_id
                saw_header = True
                continue

            header = _parse_embedded_header(line)
            if header is not None:
                field, value = header
                if field == "from" and value:
                    sender = value
                elif field == "to" and value:
                    recipients = _parse_recipients(value) or recipients
                elif field == "cc" and value:
                    cc_recipients = _parse_recipients(value) or cc_recipients
                elif field == "subject" and value:
                    subject = value
                saw_header = True
                continue

            reply_date_value = _extract_reply_date_value(line)
            if reply_date_value is not None:
                pending_date_parts = [reply_date_value]
                saw_header = True
                continue

            if saw_header:
                body_start = probe_idx
                break

            # If we haven't seen a header yet and this isn't a header, it's the body
            if not _is_reply_header_line(line) and not _embedded_message_id_from_line(line) and not _is_loose_history_start_line(line):
                body_start = probe_idx
                break

        if saw_header and body_start == 0:
            body_start = len(segment_lines)

        if pending_date_parts:
            parsed_sent_ts = _parse_embedded_sent_ts(" ".join(pending_date_parts), timezone_mode=timezone_mode)
            if parsed_sent_ts is not None:
                sent_ts = parsed_sent_ts

        body = "\n".join(segment_lines[body_start:]).strip()
        expanded.append(
            MailLike(
                message_id=message_id,
                subject=subject,
                sender=sender,
                recipients=recipients,
                sent_ts=sent_ts,
                cc_recipients=cc_recipients,
                attachments=(),
                body_text=body,
                body_html="",
            )
        )

    return tuple(expanded)


def _render_body(
    mail: MailLike,
    seen_bodies: tuple[_SeenBody, ...],
    other_message_ids: set[str],
    other_bodies: tuple[str, ...] = (),
    links: tuple[AttachmentLink, ...] = (),
    chosen_body: str | None = None,
) -> tuple[list[str], str, str]:
    selected_body = chosen_body if chosen_body is not None else _choose_body(mail, links)

    if not selected_body:
        return (["### Body", "(empty)"], "", "")

    history_trimmed_body = _trim_reply_history_lines(selected_body, other_message_ids, other_bodies)
    normalized_body = _normalize_for_comparison(history_trimmed_body)
    trimmed_duplicate = _strip_duplicate_content(
        history_trimmed_body,
        normalized_body,
        seen_bodies,
        _normalize_message_id(mail.message_id),
        other_message_ids,
    )

    if not trimmed_duplicate:
        return (["### Body", "(empty)"], history_trimmed_body, normalized_body)

    return (["### Body", trimmed_duplicate], history_trimmed_body, normalized_body)


def _encode_markdown_link_path(path: str) -> str:
    return quote(path, safe="/-_.~")


def _escape_markdown_link_label(text: str) -> str:
    return text.replace("\\", "\\\\").replace("]", "\\]").replace("[", "\\[")


def _attachment_lines(
    mail: MailLike,
    links: tuple[AttachmentLink, ...],
    rendered_inline_keys: set[str] | None = None,
) -> list[str]:
    hidden_inline_keys = rendered_inline_keys or set()
    visible_attachments = [
        attachment
        for attachment in mail.attachments
        if not any(key in hidden_inline_keys for key in _inline_reference_keys(attachment.content_id, attachment.content_location))
    ]
    visible_links = [
        link
        for link in links
        if not any(key in hidden_inline_keys for key in _inline_reference_keys(link.content_id, link.content_location))
    ]

    if not visible_attachments and not visible_links:
        return []

    links_by_name: dict[str, list[AttachmentLink]] = {}
    for link in visible_links:
        links_by_name.setdefault(link.display_name, []).append(link)

    lines = ["", "### Attachments"]
    for attachment in visible_attachments:
        matched_links = links_by_name.get(attachment.filename, [])
        link = matched_links.pop(0) if matched_links else None
        if link is not None:
            lines.append(
                f"- [{_escape_markdown_link_label(attachment.filename)}]({_encode_markdown_link_path(link.path)}) ({attachment.size_bytes} bytes)"
            )
            continue
        lines.append(f"- {_escape_markdown_link_label(attachment.filename)} ({attachment.size_bytes} bytes)")

    for remaining_links in links_by_name.values():
        for link in remaining_links:
            display_name = _escape_markdown_link_label(link.display_name)
            link_path = _encode_markdown_link_path(link.path)
            lines.append(f"- [{display_name}]({link_path})")

    return lines


def _display_message_id(mail: MailLike, idx: int) -> str:
    raw = mail.message_id.strip()
    if raw:
        return raw
    return f"generated-{mail.sent_ts}-{idx}"


def render_group_markdown(
    group: GroupedMail,
    *,
    timezone_mode: str = "local",
    attachment_links_by_message_id: Mapping[str, tuple[AttachmentLink, ...]] | None = None,
) -> str:
    sorted_mails = tuple(sorted(group.mails, key=lambda m: m.sent_ts, reverse=True))
    if len(sorted_mails) == 1:
        only_mail = sorted_mails[0]
        only_links = (attachment_links_by_message_id.get(only_mail.message_id, ())
                     if attachment_links_by_message_id else ())
        expanded = _split_embedded_mail_segments(
            only_mail,
            chosen_body=_choose_body(only_mail, only_links),
            timezone_mode=timezone_mode,
        )
    else:
        expanded = sorted_mails
    links_by_message_id = attachment_links_by_message_id or {}
    seen_bodies: tuple[_SeenBody, ...] = ()
    lines: list[str] = [
        f"# {group.subject}",
        "",
        f"- Group: {group.group_key}",
        f"- Mail count: {len(expanded)}",
        "",
    ]

    ordered_message_ids = {_normalize_message_id(mail.message_id) for mail in expanded if mail.message_id.strip()}

    for idx, mail in enumerate(expanded, start=1):
        recipients = ", ".join(mail.recipients)
        cc_recipients = ", ".join(mail.cc_recipients)
        links = links_by_message_id.get(mail.message_id, ())
        chosen_body, rendered_inline_keys = _selected_body(mail, links)
        rendered_attachment_lines = _attachment_lines(mail, links, set(rendered_inline_keys))
        attachment_count = sum(1 for line in rendered_attachment_lines if line.startswith("- [") or re.match(r"^- [^\[]", line))
        header_lines = [
            f"## Mail {idx}",
            f"- Message-ID: {_display_message_id(mail, idx)}",
            f"- Subject: {mail.subject}",
            f"- From: {mail.sender}",
            f"- To: {recipients}",
        ]
        if cc_recipients:
            header_lines = [*header_lines, f"- Cc: {cc_recipients}"]
        header_lines = [
            *header_lines,
            f"- Date: {_format_ts(mail.sent_ts, timezone_mode=timezone_mode)}",
            f"- Attachment count: {attachment_count}",
        ]
        lines.extend(header_lines)

        lines.extend(rendered_attachment_lines)
        lines.append("")
        current_message_id = _normalize_message_id(mail.message_id)
        other_message_ids = ordered_message_ids - {current_message_id}
        other_bodies = tuple(
            _choose_body(other_mail, links_by_message_id.get(other_mail.message_id, ()))
            for other_mail in expanded
            if _normalize_message_id(other_mail.message_id) != current_message_id
            and _choose_body(other_mail, links_by_message_id.get(other_mail.message_id, ()))
        )
        body_lines, original_body, normalized_body = _render_body(
            mail,
            seen_bodies,
            other_message_ids,
            other_bodies,
            links,
            chosen_body,
        )
        lines.extend(body_lines)
        if original_body and normalized_body:
            seen_bodies = (*seen_bodies, _SeenBody(original=original_body, normalized=normalized_body))
        if idx < len(expanded):
            lines.extend(["", "---", ""])
        else:
            lines.append("")

    return "\n".join(lines).rstrip() + "\n"
