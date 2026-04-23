from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Dict, Tuple

NO_SUBJECT = "(no subject)"

_EXTERNAL_PREFIX_RE = re.compile(r"^\s*\[external\]\s*", re.IGNORECASE)
_REPLY_FORWARD_PREFIX_RE = re.compile(r"^\s*(re|fw|fwd|回复|转发)\s*[:：]\s*", re.IGNORECASE)


@dataclass(frozen=True)
class AttachmentMeta:
    filename: str
    size_bytes: int
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


@dataclass(frozen=True)
class MailLike:
    message_id: str
    subject: str
    sender: str
    recipients: Tuple[str, ...]
    sent_ts: int
    cc_recipients: Tuple[str, ...] = ()
    attachments: Tuple[AttachmentMeta, ...] = ()
    body_text: str = ""
    body_html: str = ""


def normalize_subject(subject: str) -> str:
    candidate = subject.strip().lower()
    changed = True

    while changed and candidate:
        changed = False

        external_trimmed = _EXTERNAL_PREFIX_RE.sub("", candidate)
        if external_trimmed != candidate:
            candidate = external_trimmed.strip()
            changed = True

        reply_trimmed = _REPLY_FORWARD_PREFIX_RE.sub("", candidate)
        if reply_trimmed != candidate:
            candidate = reply_trimmed.strip()
            changed = True

    return candidate if candidate else NO_SUBJECT


def group_key(mail: MailLike, state: Dict[str, Dict[str, object]]) -> str:
    del state
    return normalize_subject(mail.subject)

