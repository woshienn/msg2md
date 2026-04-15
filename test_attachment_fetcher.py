from pathlib import Path

from attachment_fetcher import fetch_attachments
from attachment_indexer import AttachmentIndex


class _FakeAttachmentSource:
    def __init__(self, payload: dict[str, tuple[str, ...]]):
        self._payload = payload

    def save_attachments(self, message_id: str, output_dir: Path):
        output_dir.mkdir(parents=True, exist_ok=True)
        names = self._payload.get(message_id, ())
        paths = []
        for name in names:
            path = output_dir / name
            path.write_text("x", encoding="utf-8")
            paths.append(path)
        return tuple(paths)


def test_fetch_attachments_by_message_id(tmp_path: Path):
    index = AttachmentIndex(tmp_path / "index.json")
    index.add_message("m1", "topic__part1", "topic")
    source = _FakeAttachmentSource({"m1": ("a.txt", "b.txt")})

    stats = fetch_attachments(
        source=source,
        index=index,
        output_dir=tmp_path / "files",
        by="message-id",
        value="m1",
    )

    assert stats.requested == 1
    assert stats.downloaded == 2


def test_fetch_attachments_by_subject_file(tmp_path: Path):
    index = AttachmentIndex(tmp_path / "index.json")
    index.add_message("m1", "topic__part1", "topic")
    index.add_message("m2", "topic__part1", "topic")
    source = _FakeAttachmentSource({"m1": ("a.txt",), "m2": ("b.txt",)})

    stats = fetch_attachments(
        source=source,
        index=index,
        output_dir=tmp_path / "files",
        by="subject-file",
        value=str(tmp_path / "topic__part1.md"),
    )

    assert stats.requested == 2
    assert stats.downloaded == 2


def test_fetch_attachments_by_subject_file_uses_parent_folder_name(tmp_path: Path):
    index = AttachmentIndex(tmp_path / "index.json")
    index.add_message("m1", "topic", "topic")
    index.add_message("m2", "topic", "topic")
    source = _FakeAttachmentSource({"m1": ("a.txt",), "m2": ("b.txt",)})

    stats = fetch_attachments(
        source=source,
        index=index,
        output_dir=tmp_path / "files",
        by="subject-file",
        value=str(tmp_path / "topic" / "2026.04.12-2026.05.12.md"),
    )

    assert stats.requested == 2
    assert stats.downloaded == 2
