from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, FrozenSet, Tuple

REPLY_FORWARD_PREFIXES = ("re:", "fw:", "fwd:")
NO_SUBJECT = "(no subject)"
SECONDS_30_DAYS = 30 * 24 * 3600


@dataclass(frozen=True)
class AttachmentMeta:
    filename: str
    size_bytes: int


@dataclass(frozen=True)
class MailLike:
    message_id: str
    subject: str
    sender: str
    recipients: Tuple[str, ...]
    sent_ts: int
    attachments: Tuple[AttachmentMeta, ...] = ()
    body_text: str = ""
    body_html: str = ""


def normalize_subject(subject: str) -> str:
    candidate = subject.strip().lower()
    changed = True

    while changed and candidate:
        changed = False
        for prefix in REPLY_FORWARD_PREFIXES:
            if candidate.startswith(prefix):
                candidate = candidate[len(prefix) :].strip()
                changed = True

    return candidate if candidate else NO_SUBJECT


def _participants(mail: MailLike) -> FrozenSet[str]:
    values = (mail.sender, *mail.recipients)
    normalized = tuple(v.strip().lower() for v in values if v and v.strip())
    return frozenset(normalized)


def _overlap_ratio(a: FrozenSet[str], b: FrozenSet[str]) -> float:
    if not a or not b:
        return 0.0
    intersection = len(a.intersection(b))
    return intersection / min(len(a), len(b))


def group_key(mail: MailLike, state: Dict[str, Dict[str, object]]) -> str:
    base = normalize_subject(mail.subject)
    participants = _participants(mail)

    entry = state.get(base)
    if entry is None:
        state[base] = {
            "part": 1,
            "last_ts": mail.sent_ts,
            "participants": participants,
        }
        return f"{base}__part1"

    part = int(entry["part"])
    last_ts = int(entry["last_ts"])
    last_participants = entry["participants"]
    time_gap = abs(mail.sent_ts - last_ts)
    overlap = _overlap_ratio(participants, last_participants)

    should_split = time_gap > SECONDS_30_DAYS or overlap < 0.5
    next_part = part + 1 if should_split else part

    state[base] = {
        "part": next_part,
        "last_ts": mail.sent_ts,
        "participants": participants,
    }
    return f"{base}__part{next_part}"
