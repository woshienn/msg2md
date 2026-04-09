from datetime import datetime, timezone
from pathlib import Path

from attachment_indexer import AttachmentIndex
from main import FakeMailSource, _safe_filename, export_all
from subject_grouper import MailLike


def _mail(mid: str, subject: str, sender: str, recipients: tuple[str, ...], ts: int) -> MailLike:
    return MailLike(
        message_id=mid,
        subject=subject,
        sender=sender,
        recipients=recipients,
        sent_ts=ts,
    )


def _ts(day: str) -> int:
    value = datetime.strptime(day, "%Y-%m-%d")
    return int(value.replace(tzinfo=timezone.utc).timestamp())


def test_export_all_writes_grouped_markdown_and_state(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Design Review", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("2", "RE: Design Review", "b@example.com", ("a@example.com",), 1_700_000_100),
        )
    )

    stats = export_all(output_dir=output_dir, state_path=state_path, index_path=index_path, source=source)

    assert stats.total == 2
    assert stats.exported == 2
    assert stats.skipped == 0
    assert stats.files_written == 1

    md_file = output_dir / "design review__part1.md"
    assert md_file.exists()
    content = md_file.read_text(encoding="utf-8")
    assert "- Mail count: 2" in content
    assert "- Message-ID: 1" in content
    assert "- Message-ID: 2" in content


def test_export_all_is_idempotent_for_same_messages(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    mails = (
        _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        _mail("2", "RE: Topic", "b@example.com", ("a@example.com",), 1_700_000_100),
    )

    first = export_all(output_dir=output_dir, state_path=state_path, index_path=index_path, source=FakeMailSource(mails=mails))
    second = export_all(output_dir=output_dir, state_path=state_path, index_path=index_path, source=FakeMailSource(mails=mails))

    assert first.exported == 2
    assert second.exported == 0
    assert second.skipped == 2
    assert second.files_written == 0


def test_export_all_splits_parts_for_large_time_gap(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "status sync", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("2", "RE: status sync", "a@example.com", ("b@example.com",), 1_700_000_000 + 31 * 24 * 3600),
        )
    )

    stats = export_all(output_dir=output_dir, state_path=state_path, index_path=index_path, source=source)

    assert stats.files_written == 2
    assert (output_dir / "status sync__part1.md").exists()
    assert (output_dir / "status sync__part2.md").exists()


def test_export_all_writes_attachment_index(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        )
    )

    export_all(output_dir=output_dir, state_path=state_path, index_path=index_path, source=source)

    index = AttachmentIndex(index_path)
    assert index.message_ids_for_group("topic__part1") == ("1",)


def test_export_all_filters_with_since_and_until(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), _ts("2026-01-01")),
            _mail("2", "Topic", "a@example.com", ("b@example.com",), _ts("2026-01-10")),
            _mail("3", "Topic", "a@example.com", ("b@example.com",), _ts("2026-01-15")),
            _mail("4", "Topic", "a@example.com", ("b@example.com",), _ts("2026-01-20")),
            _mail("5", "Topic", "a@example.com", ("b@example.com",), _ts("2026-01-20") + 12 * 3600),
            _mail("6", "Topic", "a@example.com", ("b@example.com",), _ts("2026-02-01")),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        since_ts=_ts("2026-01-10"),
        until_ts=_ts("2026-01-20",) + 23 * 3600 + 59 * 60 + 59,
    )

    assert stats.total == 6
    assert stats.exported == 4
    assert stats.skipped == 2


def test_safe_filename_replaces_invalid_characters():
    raw = 'topic<>:"/\\|?*\n\r\tname'
    result = _safe_filename(raw)

    assert result.startswith("topic")
    assert result.endswith("name")
    for ch in '<>:"/\\|?*\n\r\t':
        assert ch not in result


def test_safe_filename_truncates_long_name_with_hash_suffix():
    long_name = "a" * 300
    result = _safe_filename(long_name)

    assert len(result) <= 120
    assert result != long_name
    assert "_" in result
