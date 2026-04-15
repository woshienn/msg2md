from datetime import datetime, timezone
from pathlib import Path

from attachment_indexer import AttachmentIndex
from main import ATTACHMENT_DIR_NAME, FakeMailSource, _attachment_message_dir_name, _safe_filename, export_all
from subject_grouper import AttachmentMeta, MailLike


def _mail(
    mid: str,
    subject: str,
    sender: str,
    recipients: tuple[str, ...],
    ts: int,
    attachments: tuple[AttachmentMeta, ...] = (),
    body_text: str = "",
    body_html: str = "",
) -> MailLike:
    return MailLike(
        message_id=mid,
        subject=subject,
        sender=sender,
        recipients=recipients,
        sent_ts=ts,
        attachments=attachments,
        body_text=body_text,
        body_html=body_html,
    )


def _ts(day: str) -> int:
    value = datetime.strptime(day, "%Y-%m-%d")
    return int(value.replace(tzinfo=timezone.utc).timestamp())


def _day(ts: int) -> str:
    return datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d")


class _FakeAttachmentMailSource:
    def __init__(self, mails: tuple[MailLike, ...], attachments_by_message_id: dict[str, tuple[str, ...]]):
        self._mails = mails
        self._attachments_by_message_id = attachments_by_message_id
        self.saved_calls: list[tuple[str, Path]] = []

    def iter_all_mails(self, folders=None):
        return iter(self._mails)

    def save_attachments(self, message_id: str, output_dir: Path) -> tuple[Path, ...]:
        self.saved_calls = [*self.saved_calls, (message_id, output_dir)]
        names = self._attachments_by_message_id.get(message_id, ())
        return tuple(output_dir / name for name in names)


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

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.total == 2
    assert stats.exported == 2
    assert stats.skipped == 0
    assert stats.files_written == 1

    subject_dir = output_dir / f"{_day(1_700_000_100)}_design review__part1"
    md_file = subject_dir / "thread.md"
    assert md_file.exists()
    content = md_file.read_text(encoding="utf-8")
    assert "- Mail count: 2" in content
    assert "- Message-ID: 1" in content
    assert "- Message-ID: 2" in content


def test_export_all_strips_reply_history_to_avoid_repeated_thread_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Initial decision\nKeep option A",
            ),
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Follow-up update\nMerged to master\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "Initial decision\n"
                    "Keep option A"
                ),
            ),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.exported == 2
    subject_dir = output_dir / f"{_day(1_700_000_100)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert "Follow-up update" in content
    assert "Merged to master" in content
    assert content.count("Initial decision") == 1
    assert content.count("Keep option A") == 1


def test_export_all_strips_unquoted_reply_header_block_to_avoid_duplicate_thread_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                body_text="Initial decision\nKeep option A",
            ),
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Follow-up update\nMerged to master\n\n"
                    "From: a@example.com\n"
                    "Sent: Monday\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n"
                    "Initial decision\n"
                    "Keep option A"
                ),
            ),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.exported == 2
    subject_dir = output_dir / f"{_day(1_700_000_100)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert "Follow-up update" in content
    assert "Merged to master" in content
    assert content.count("Initial decision") == 1
    assert content.count("Keep option A") == 1


def test_export_all_skips_duplicate_message_ids_in_single_run(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("1", "RE: Topic", "a@example.com", ("b@example.com",), 1_700_000_100),
            _mail("2", "RE: Topic", "b@example.com", ("a@example.com",), 1_700_000_200),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.total == 3
    assert stats.exported == 2
    assert stats.skipped == 1
    assert stats.files_written == 1

    subject_dir = output_dir / f"{_day(1_700_000_200)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert content.count("- Message-ID: 1") == 1
    assert content.count("- Message-ID: 2") == 1


def test_export_all_skips_already_processed_messages(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    mails = (
        _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        _mail("2", "RE: Topic", "b@example.com", ("a@example.com",), 1_700_000_100),
    )

    first = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=FakeMailSource(mails=mails),
        timezone_mode="utc",
    )
    second = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=FakeMailSource(mails=mails),
        timezone_mode="utc",
    )

    assert first.exported == 2
    assert second.exported == 0
    assert second.skipped == 2
    assert second.files_written == 0


def test_export_all_splits_parts_for_large_time_gap(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    first_ts = 1_700_000_000
    second_ts = 1_700_000_000 + 31 * 24 * 3600
    source = FakeMailSource(
        mails=(
            _mail("1", "status sync", "a@example.com", ("b@example.com",), first_ts),
            _mail("2", "RE: status sync", "a@example.com", ("b@example.com",), second_ts),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.files_written == 2
    assert (output_dir / f"{_day(first_ts)}_status sync__part1" / "thread.md").exists()
    assert (output_dir / f"{_day(second_ts)}_status sync__part2" / "thread.md").exists()


def test_export_all_writes_attachment_index(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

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
        until_ts=_ts("2026-01-20") + 23 * 3600 + 59 * 60 + 59,
        timezone_mode="utc",
    )

    assert stats.total == 6
    assert stats.exported == 4
    assert stats.skipped == 2


def test_export_all_with_attachments_writes_links_and_counts(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"

    source = _FakeAttachmentMailSource(
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                attachments=(AttachmentMeta(filename="a.pdf", size_bytes=100),),
            ),
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                attachments=(AttachmentMeta(filename="b.png", size_bytes=200),),
            ),
        ),
        attachments_by_message_id={
            "1": ("a.pdf",),
            "2": ("b.png",),
        },
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
        with_attachments=True,
    )

    assert stats.attachments_downloaded == 2
    assert len(source.saved_calls) == 2

    subject_dir = output_dir / f"{_day(1_700_000_100)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert f"[a.pdf]({ATTACHMENT_DIR_NAME}/{_attachment_message_dir_name('1')}/a.pdf) (100 bytes)" in content
    assert f"[b.png]({ATTACHMENT_DIR_NAME}/{_attachment_message_dir_name('2')}/b.png) (200 bytes)" in content


def test_export_all_with_attachments_accepts_absolute_saved_paths_with_relative_output_dir(tmp_path: Path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    relative_output = Path("exports/md")
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"

    class _AbsolutePathAttachmentSource:
        def iter_all_mails(self, folders=None):
            return iter(
                (
                    _mail(
                        "1",
                        "Topic",
                        "a@example.com",
                        ("b@example.com",),
                        1_700_000_000,
                        attachments=(AttachmentMeta(filename="a.pdf", size_bytes=100),),
                    ),
                )
            )

        def save_attachments(self, message_id: str, output_dir: Path) -> tuple[Path, ...]:
            output_dir.mkdir(parents=True, exist_ok=True)
            saved = (output_dir / "a.pdf").resolve()
            saved.write_text("x", encoding="utf-8")
            return (saved,)

    source = _AbsolutePathAttachmentSource()

    stats = export_all(
        output_dir=relative_output,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
        with_attachments=True,
    )

    assert stats.exported == 1
    subject_dir = relative_output / f"{_day(1_700_000_000)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert f"[a.pdf]({ATTACHMENT_DIR_NAME}/{_attachment_message_dir_name('1')}/a.pdf) (100 bytes)" in content






def test_export_all_with_attachments_uses_saved_names_when_metadata_missing(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"

    source = _FakeAttachmentMailSource(
        mails=(
            _mail(
                "1",
                "Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                attachments=(),
            ),
        ),
        attachments_by_message_id={
            "1": ("downloaded.pdf",),
        },
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
        with_attachments=True,
    )

    assert stats.attachments_downloaded == 1
    subject_dir = output_dir / f"{_day(1_700_000_000)}_topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert f"[downloaded.pdf]({ATTACHMENT_DIR_NAME}/{_attachment_message_dir_name('1')}/downloaded.pdf)" in content



def test_export_all_with_attachments_uses_short_attachment_directories(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    long_message_id = "A" * 180

    source = _FakeAttachmentMailSource(
        mails=(
            _mail(
                long_message_id,
                "Very Long Topic",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                attachments=(AttachmentMeta(filename="report.pdf", size_bytes=100),),
            ),
        ),
        attachments_by_message_id={
            long_message_id: ("report.pdf",),
        },
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
        with_attachments=True,
    )

    saved_message_id, saved_dir = source.saved_calls[0]
    assert saved_message_id == long_message_id
    assert saved_dir.parent.name == ATTACHMENT_DIR_NAME
    assert saved_dir.name == _attachment_message_dir_name(long_message_id)
    assert len(saved_dir.name) < 20

    subject_dir = output_dir / f"{_day(1_700_000_000)}_very long topic__part1"
    md_file = subject_dir / "thread.md"
    content = md_file.read_text(encoding="utf-8")
    assert f"[report.pdf]({ATTACHMENT_DIR_NAME}/{_attachment_message_dir_name(long_message_id)}/report.pdf)" in content




def test_export_all_does_not_mark_state_when_write_fails(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        )
    )

    class _BrokenPath:
        def write_text(self, *args, **kwargs):
            raise OSError("disk full")

    class _BrokenDateDir:
        def __truediv__(self, _name):
            return _BrokenPath()

        def mkdir(self, *args, **kwargs):
            return None

        def resolve(self):
            return self

    class _BrokenOutputDir:
        def __truediv__(self, _name):
            return _BrokenDateDir()

        def mkdir(self, *args, **kwargs):
            return None

    try:
        export_all(
            output_dir=_BrokenOutputDir(),
            state_path=state_path,
            index_path=index_path,
            source=source,
            timezone_mode="utc",
        )
        assert False, "expected OSError"
    except OSError:
        pass

    store = AttachmentIndex(index_path)
    assert store.message_ids_for_group("topic__part1") == ()
    assert not state_path.exists()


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
