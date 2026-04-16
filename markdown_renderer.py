from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import re
from typing import Mapping, Tuple

from html_to_markdown import html_to_markdown
from subject_grouper import MailLike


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
    r"^-{2,}\s*(original message|原始邮件)\s*-{2,}$", re.IGNORECASE
)
_ON_WROTE_RE = re.compile(r"^(on\s+.+\s+wrote:|在\s*.+\s*写道[:：])\s*$", re.IGNORECASE)
_REPLY_HEADER_FIELD_RE = re.compile(
    r"^(from|sent|to|subject|date|发件人|发送时间|收件人|主题|日期)\s*[:：]\s*",
    re.IGNORECASE,
)
_REPLY_DATE_FIELD_RE = re.compile(r"^(sent|date|发送时间|日期)\s*[:：]\s*", re.IGNORECASE)
_MESSAGE_ID_LINE_RE = re.compile(r"^\s*message-id\s*[:：]\s*<?([^>\s]+)>?\s*$", re.IGNORECASE)
_LOOSE_HISTORY_START_RE = re.compile(r"^(from|收件人)\s*[:：]\s*", re.IGNORECASE)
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
        remaining = "\n".join(lines[start_idx:])
        normalized_remaining = _normalize_for_comparison(remaining)

        if not normalized_remaining or len(normalized_remaining) <= 50:
            continue

        for seen in seen_bodies:
            normalized_seen = _normalize_for_comparison(seen)
            if not normalized_seen or len(normalized_seen) <= 50:
                continue

            if normalized_seen not in normalized_remaining:
                continue

            candidate_length = len(normalized_seen)
            if candidate_length > best_length:
                best_idx = start_idx
                best_length = candidate_length

    return best_idx


def _strip_duplicate_content(
    body: str,
    seen_bodies: set[str],
    current_message_id: str,
    other_message_ids: set[str],
) -> str:
    if not body or not seen_bodies:
        return body

    lines = body.splitlines()
    message_id_to_keep: str | None = None

    for start_idx in range(len(lines)):
        remaining = "\n".join(lines[start_idx:])
        normalized_remaining = _normalize_for_comparison(remaining)
        if not normalized_remaining or len(normalized_remaining) <= 50:
            continue

        matched_message_id = _message_id_in_line(lines[start_idx])
        if matched_message_id:
            message_id_to_keep = matched_message_id

        for seen in seen_bodies:
            normalized_seen = _normalize_for_comparison(seen)
            if not normalized_seen or len(normalized_seen) <= 50:
                continue
            if normalized_seen not in normalized_remaining:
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
    return bool(_REPLY_HEADER_FIELD_RE.match(_strip_quote_marker(line).strip()))


def _is_reply_date_line(line: str) -> bool:
    return bool(_REPLY_DATE_FIELD_RE.match(_strip_quote_marker(line).strip()))


def _normalize_message_id(message_id: str) -> str:
    return message_id.strip().strip("<>").lower()


def _embedded_message_id_from_line(line: str) -> str | None:
    matched = _MESSAGE_ID_LINE_RE.match(_strip_quote_marker(line).strip())
    if not matched:
        return None
    return _normalize_message_id(matched.group(1))


def _is_loose_history_start_line(line: str) -> bool:
    return bool(_LOOSE_HISTORY_START_RE.match(_strip_quote_marker(line).strip()))


def _has_loose_history_context(lines: list[str], idx: int, line: str) -> bool:
    if line.lstrip().startswith(">"):
        return True
    if idx == 0:
        return False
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
    for idx, line in enumerate(lines):
        if not _is_reply_header_line(line):
            continue

        matched = 0
        has_date_field = False
        has_sender_field = False
        has_recipient_or_subject = False

        for probe in lines[idx : idx + 8]:
            probe_stripped = probe.strip()
            if not probe_stripped:
                break
            if not _is_reply_header_line(probe):
                break

            matched += 1
            probe_content = _strip_quote_marker(probe).strip()
            if _is_reply_date_line(probe):
                has_date_field = True
            if re.match(r"^(from|发件人)\s*[:：]\s*", probe_content, re.IGNORECASE):
                has_sender_field = True
            if re.match(r"^(to|subject|收件人|主题)\s*[:：]\s*", probe_content, re.IGNORECASE):
                has_recipient_or_subject = True

        if matched >= 2 and has_sender_field and (has_date_field or has_recipient_or_subject):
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



def _should_prefer_html(mail: MailLike) -> bool:
    return "<table" in mail.body_html.lower()


def _render_body(mail: MailLike, seen_bodies: set[str], other_message_ids: set[str]) -> tuple[list[str], str]:
    plain = _normalize_body_text(mail.body_text) if mail.body_text else ""
    html_converted = ""

    if mail.body_html:
        html_converted = html_to_markdown(mail.body_html)

    chosen_body = ""
    if html_converted and (_should_prefer_html(mail) or not plain):
        chosen_body = html_converted
    elif plain:
        chosen_body = plain
    elif html_converted:
        chosen_body = html_converted

    if not chosen_body:
        return (["### Body", "(empty)"], "")

    trimmed_duplicate = _strip_duplicate_content(
        chosen_body,
        seen_bodies,
        _normalize_message_id(mail.message_id),
        other_message_ids,
    )

    if not trimmed_duplicate:
        return (["### Body", "(empty)"], chosen_body)

    return (["### Body", trimmed_duplicate], chosen_body)


def _attachment_lines(mail: MailLike, links: tuple[str, ...]) -> list[str]:
    if not mail.attachments and not links:
        return []

    lines = ["### Attachments"]
    max_len = max(len(mail.attachments), len(links))

    for index in range(max_len):
        attachment = mail.attachments[index] if index < len(mail.attachments) else None
        link = links[index] if index < len(links) else None

        if attachment is not None and link is not None:
            lines.append(f"- [{attachment.filename}]({link}) ({attachment.size_bytes} bytes)")
            continue

        if attachment is not None:
            lines.append(f"- {attachment.filename} ({attachment.size_bytes} bytes)")
            continue

        fallback_name = link.split("/")[-1] if link else "attachment"
        lines.append(f"- [{fallback_name}]({link})")

    return lines


def render_group_markdown(
    group: GroupedMail,
    *,
    timezone_mode: str = "local",
    attachment_links_by_message_id: Mapping[str, tuple[str, ...]] | None = None,
) -> str:
    ordered = tuple(sorted(group.mails, key=lambda m: m.sent_ts, reverse=True))
    links_by_message_id = attachment_links_by_message_id or {}
    seen_bodies: set[str] = set()
    lines: list[str] = [
        f"# {group.subject}",
        "",
        f"- Group: {group.group_key}",
        f"- Mail count: {len(ordered)}",
        "",
    ]

    ordered_message_ids = {_normalize_message_id(mail.message_id) for mail in ordered if mail.message_id.strip()}

    for idx, mail in enumerate(ordered, start=1):
        recipients = ", ".join(mail.recipients)
        cc_recipients = ", ".join(mail.cc_recipients)
        links = links_by_message_id.get(mail.message_id, ())
        attachment_count = len(links) if links else len(mail.attachments)
        header_lines = [
            f"## Mail {idx}",
            f"- Message-ID: {mail.message_id}",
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


        lines.extend(_attachment_lines(mail, links))
        current_message_id = _normalize_message_id(mail.message_id)
        other_message_ids = ordered_message_ids - {current_message_id}
        body_lines, original_body = _render_body(mail, seen_bodies, other_message_ids)
        lines.extend(body_lines)
        if original_body:
            seen_bodies.add(original_body)
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


