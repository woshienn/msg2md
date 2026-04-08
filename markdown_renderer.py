from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Tuple

from html_to_markdown import html_to_markdown
from subject_grouper import MailLike


@dataclass(frozen=True)
class GroupedMail:
    group_key: str
    subject: str
    mails: Tuple[MailLike, ...]


def _format_ts(ts: int) -> str:
    return datetime.fromtimestamp(ts, tz=timezone.utc).isoformat()


def _render_body(mail: MailLike) -> list[str]:
    if mail.body_text:
        return ["### Body", mail.body_text]
    if mail.body_html:
        converted = html_to_markdown(mail.body_html)
        if converted:
            return ["### Body", converted]
    return ["### Body", "(empty)"]


def render_group_markdown(group: GroupedMail) -> str:
    ordered = tuple(sorted(group.mails, key=lambda m: m.sent_ts))
    lines: list[str] = [
        f"# {group.subject}",
        "",
        f"- Group: {group.group_key}",
        f"- Mail count: {len(ordered)}",
        "",
    ]

    for idx, mail in enumerate(ordered, start=1):
        recipients = ", ".join(mail.recipients)
        lines.extend(
            [
                f"## Mail {idx}",
                f"- Message-ID: {mail.message_id}",
                f"- Subject: {mail.subject}",
                f"- From: {mail.sender}",
                f"- To: {recipients}",
                f"- Date: {_format_ts(mail.sent_ts)}",
                f"- Attachment count: {len(mail.attachments)}",
            ]
        )

        if mail.attachments:
            lines.append("### Attachments")
            for attachment in mail.attachments:
                lines.append(f"- {attachment.filename} ({attachment.size_bytes} bytes)")

        lines.extend(_render_body(mail))
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"

