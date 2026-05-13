from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, Tuple


@dataclass(frozen=True)
class IndexedMessage:
    message_id: str
    group_key: str
    subject: str


class AttachmentIndex:
    def __init__(self, path: Path) -> None:
        self._path = path
        self._items = self._load()

    def add_message(self, message_id: str, group_key: str, subject: str) -> bool:
        if message_id in self._items:
            return False
        next_items: Dict[str, IndexedMessage] = dict(self._items)
        next_items[message_id] = IndexedMessage(
            message_id=message_id,
            group_key=group_key,
            subject=subject,
        )
        self._items = next_items
        self._save()
        return True

    def add_messages(self, rows: Iterable[tuple[str, str, str]], *, replace: bool = False) -> int:
        next_items: Dict[str, IndexedMessage] = dict(self._items)
        written = 0

        for message_id, group_key, subject in rows:
            next_item = IndexedMessage(
                message_id=message_id,
                group_key=group_key,
                subject=subject,
            )
            if not replace and message_id in next_items:
                continue
            if next_items.get(message_id) == next_item:
                continue
            next_items[message_id] = next_item
            written += 1

        if written == 0:
            return 0

        self._items = next_items
        self._save()
        return written

    def message_ids_for_group(self, group_key: str) -> Tuple[str, ...]:
        return tuple(
            msg.message_id
            for msg in self._items.values()
            if msg.group_key == group_key
        )

    def all_items(self) -> Tuple[IndexedMessage, ...]:
        return tuple(self._items.values())

    def _load(self) -> Dict[str, IndexedMessage]:
        if not self._path.exists():
            return {}
        payload = json.loads(self._path.read_text(encoding="utf-8"))
        rows = payload.get("messages", [])
        loaded: Dict[str, IndexedMessage] = {}
        for row in rows:
            message_id = str(row.get("message_id", "")).strip()
            if not message_id:
                continue
            loaded[message_id] = IndexedMessage(
                message_id=message_id,
                group_key=str(row.get("group_key", "")).strip(),
                subject=str(row.get("subject", "")).strip(),
            )
        return loaded

    def _save(self) -> None:
        rows = [
            {
                "message_id": item.message_id,
                "group_key": item.group_key,
                "subject": item.subject,
            }
            for item in self._items.values()
        ]
        payload = {"version": 1, "messages": rows}
        self._path.parent.mkdir(parents=True, exist_ok=True)
        self._path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True),
            encoding="utf-8",
        )
