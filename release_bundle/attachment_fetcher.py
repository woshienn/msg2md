from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Protocol, Tuple

from attachment_indexer import AttachmentIndex


class AttachmentSource(Protocol):
    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[Path, ...]: ...


@dataclass(frozen=True)
class FetchStats:
    requested: int
    downloaded: int


def _resolve_message_ids(index: AttachmentIndex, by: str, value: str) -> Tuple[str, ...]:
    if by == "message-id":
        normalized = value.strip()
        return (normalized,) if normalized else ()

    if by == "subject-file":
        path_value = Path(value)
        group_key = path_value.parent.name.strip()
        if group_key:
            by_parent = index.message_ids_for_group(group_key)
            if by_parent:
                return by_parent
        return index.message_ids_for_group(path_value.stem)

    raise ValueError(f"unsupported selector: {by}")


def fetch_attachments(
    *,
    source: AttachmentSource,
    index: AttachmentIndex,
    output_dir: Path,
    by: str,
    value: str,
) -> FetchStats:
    message_ids = _resolve_message_ids(index, by=by, value=value)
    output_dir.mkdir(parents=True, exist_ok=True)

    downloaded = 0
    for message_id in message_ids:
        files = source.save_attachments(message_id, output_dir)
        downloaded += len(files)

    return FetchStats(requested=len(message_ids), downloaded=downloaded)
