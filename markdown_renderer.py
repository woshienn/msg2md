from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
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


def _should_prefer_html(mail: MailLike) -> bool:
    return "<table" in mail.body_html.lower()


def _render_body(mail: MailLike) -> list[str]:
    plain = _normalize_body_text(mail.body_text) if mail.body_text else ""

    if mail.body_html:
        converted = html_to_markdown(mail.body_html)
        if converted and (_should_prefer_html(mail) or not plain):
            return ["### Body", converted]

    if plain:
        return ["### Body", plain]

    if mail.body_html:
        converted = html_to_markdown(mail.body_html)
        if converted:
            return ["### Body", converted]

    return ["### Body", "(empty)"]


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
    ordered = tuple(sorted(group.mails, key=lambda m: m.sent_ts))
    links_by_message_id = attachment_links_by_message_id or {}
    lines: list[str] = [
        f"# {group.subject}",
        "",
        f"- Group: {group.group_key}",
        f"- Mail count: {len(ordered)}",
        "",
    ]

    for idx, mail in enumerate(ordered, start=1):
        recipients = ", ".join(mail.recipients)
        links = links_by_message_id.get(mail.message_id, ())
        attachment_count = len(links) if links else len(mail.attachments)
        lines.extend(
            [
                f"## Mail {idx}",
                f"- Message-ID: {mail.message_id}",
                f"- Subject: {mail.subject}",
                f"- From: {mail.sender}",
                f"- To: {recipients}",
                f"- Date: {_format_ts(mail.sent_ts, timezone_mode=timezone_mode)}",
                f"- Attachment count: {attachment_count}",
            ]
        )

        lines.extend(_attachment_lines(mail, links))
        lines.extend(_render_body(mail))
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"

