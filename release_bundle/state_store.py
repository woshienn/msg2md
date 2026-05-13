from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, Mapping

STATE_VERSION = 1


@dataclass(frozen=True)
class ExportState:
    version: int
    processed: Mapping[str, str]


class StateStore:
    def __init__(self, path: Path) -> None:
        self._path = path
        self._state = self._load()

    def is_processed(self, message_id: str) -> bool:
        return message_id in self._state.processed

    def mark_processed(self, message_id: str, group_key: str) -> bool:
        if self.is_processed(message_id):
            return False

        next_processed: Dict[str, str] = dict(self._state.processed)
        next_processed[message_id] = group_key

        self._state = ExportState(version=STATE_VERSION, processed=next_processed)
        self._save(self._state)
        return True

    def mark_processed_many(self, rows: Iterable[tuple[str, str]], *, replace: bool = False) -> int:
        next_processed: Dict[str, str] = dict(self._state.processed)
        written = 0

        for message_id, group_key in rows:
            if not replace and message_id in next_processed:
                continue
            if next_processed.get(message_id) == group_key:
                continue
            next_processed[message_id] = group_key
            written += 1

        if written == 0:
            return 0

        self._state = ExportState(version=STATE_VERSION, processed=next_processed)
        self._save(self._state)
        return written

    def _load(self) -> ExportState:
        if not self._path.exists():
            return ExportState(version=STATE_VERSION, processed={})

        raw = json.loads(self._path.read_text(encoding="utf-8"))
        version = int(raw.get("version", STATE_VERSION))
        processed = raw.get("processed", {})
        normalized = {
            str(message_id): str(group_key)
            for message_id, group_key in processed.items()
        }
        return ExportState(version=version, processed=normalized)

    def _save(self, state: ExportState) -> None:
        payload = {
            "version": state.version,
            "processed": dict(state.processed),
        }
        self._path.parent.mkdir(parents=True, exist_ok=True)
        self._path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True),
            encoding="utf-8",
        )
