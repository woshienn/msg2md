import pytest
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
    cc_recipients: tuple[str, ...] = (),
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
        cc_recipients=cc_recipients,
        attachments=attachments,
        body_text=body_text,
        body_html=body_html,
    )


def _ts(day: str) -> int:
    value = datetime.strptime(day, "%Y-%m-%d")
    return int(value.replace(tzinfo=timezone.utc).timestamp())


def _range_filename(*timestamps: int) -> str:
    start_ts = min(timestamps)
    end_ts = max(timestamps)
    start = datetime.fromtimestamp(start_ts, tz=timezone.utc).strftime("%Y.%m.%d")
    end = datetime.fromtimestamp(end_ts, tz=timezone.utc).strftime("%Y.%m.%d")
    return f"{start}-{end}.md"


def _only_md_file(subject_dir: Path) -> Path:
    md_files = tuple(subject_dir.glob("*.md"))
    assert len(md_files) == 1
    return md_files[0]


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



def test_export_all_writes_grouped_markdown(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "1",
                "Design Review",
                "a@example.com",
                ("b@example.com",),
                1_700_000_000,
                cc_recipients=("cc@example.com",),
            ),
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

    subject_dir = output_dir / "design review"
    md_file = _only_md_file(subject_dir)
    assert md_file.exists()
    assert md_file.name == _range_filename(1_700_000_000, 1_700_000_100)
    content = md_file.read_text(encoding="utf-8")
    assert "- Mail count: 2" in content
    assert "- Message-ID: 1" in content
    assert "- Message-ID: 2" in content
    assert "- Cc: cc@example.com" in content
    assert "\n---\n\n## Mail 2\n" in content


def test_export_all_merges_re_fw_and_external_into_one_subject_folder(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Project Update", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("2", "RE: Project Update", "b@example.com", ("a@example.com",), 1_700_000_100),
            _mail("3", "[EXTERNAL] FW: Project Update", "c@example.com", ("d@example.com",), 1_700_000_200),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.files_written == 1
    subject_dir = output_dir / "project update"
    md_file = _only_md_file(subject_dir)
    assert md_file.exists()
    assert md_file.name == _range_filename(1_700_000_000, 1_700_000_100, 1_700_000_200)
    content = md_file.read_text(encoding="utf-8")
    assert content.count("- Message-ID:") == 3
    assert list(output_dir.glob("*__part*")) == []


def test_export_all_prefers_html_when_outlook_reply_separator_present(tmp_path: Path):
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
                body_text="Old content",
            ),
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text="Latest update\nPlease proceed\n\nFrom: a@example.com\nSent: Monday\nOld content",
                body_html=(
                    "<p>Latest update</p>"
                    "<p>Please proceed</p>"
                    "<div style='border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0in 0in 0in'>"
                    "<p><b>From:</b> a@example.com</p>"
                    "<p><b>Sent:</b> Monday</p>"
                    "<p>Old content</p>"
                    "</div>"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert content.count("Old content") == 1
    assert "\n---\n\n## Mail 2\n" in content



def test_export_all_keeps_wrapped_sent_headers_out_of_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "发送时间: Thursday, April 16,\n"
                    "Sent: 2026年4月16日\n"
                    "17:06\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert "- Mail count: 2" in content
    assert "### Body\n发送时间: Thursday, April 16," not in content
    assert "### Body\nSent: 2026年4月16日" not in content
    assert "### Body\n17:06" not in content



def test_export_all_expands_single_embedded_history_with_blank_line_before_from(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                1_700_000_100,
                body_text=(
                    "Latest update\nLink: https://example.com/\n\n"
                    "-----Original Message-----\n\n"
                    "From: JI, Alice <alice@example.com>\n"
                    "Sent: Monday\n"
                    "To: Bob <bob@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert "- Mail count: 2" in content
    assert content.count("## Mail ") == 2
    assert "-----Original Message-----" not in content
    assert "- From: JI, Alice <alice@example.com>" in content




def test_export_all_keeps_embedded_importance_and_date_headers_out_of_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "Importance: High\n"
                    "Sent: 2026年4月16日\n"
                    "23:41\n"
                    "发送时间: Thursday, April 16, 2026 5:27 PM\n"
                    "收件人: Leng <leng@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert "- Mail count: 2" in content
    assert "### Body\nImportance: High" not in content
    assert "### Body\nSent: 2026年4月16日" not in content
    assert "### Body\n发送时间: Thursday, April 16, 2026 5:27 PM" not in content
    assert "### Body\n收件人: Leng <leng@example.com>" not in content
    assert "Old content" in content



def test_export_all_uses_embedded_history_dates_in_filename_range(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Thursday, April 16, 2026 5:27 PM\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    assert md_file.name == _range_filename(_ts("2026-04-16"), _ts("2026-04-22"))





def test_export_all_keeps_wrapped_embedded_recipient_headers_out_of_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Thursday, April 16, 2026 5:27 PM\n"
                    "To: Jane <jane@example.com>;\n"
                    " Bob <bob@example.com>\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert "- Mail count: 2" in content
    assert "### Body\nBob <bob@example.com>" not in content
    assert "Old content" in content



def test_export_all_uses_local_timezone_for_embedded_history_filename_range(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "From: a@example.com\n"
                    "Sent: Thursday, April 16, 2026 11:30 PM\n"
                    "To: b@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="local",
    )

    md_file = _only_md_file(output_dir / "topic")
    assert md_file.name.startswith("2026.04.16-")



def test_export_all_keeps_unique_forwarded_history_in_multi_mail_thread(tmp_path: Path):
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
                    "Latest update\nPlease review\n\n"
                    "-----Original Message-----\n"
                    "From: vendor@example.com\n"
                    "Sent: Sunday\n"
                    "To: team@example.com\n"
                    "Subject: External context\n\n"
                    "Vendor note\nUnique attachment status"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    md_file = _only_md_file(output_dir / "topic")
    content = md_file.read_text(encoding="utf-8")

    assert "Latest update" in content
    assert "Vendor note" in content
    assert "Unique attachment status" in content
    assert "Initial decision" in content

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

    subject_dir = output_dir / "topic"
    md_file = _only_md_file(subject_dir)
    assert md_file.name == _range_filename(1_700_000_000, 1_700_000_200)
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


def test_export_all_appends_new_message_to_existing_subject_file_on_next_run(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"

    first_run = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
        )
    )
    second_run = FakeMailSource(
        mails=(
            _mail("2", "RE: Topic", "b@example.com", ("a@example.com",), 1_700_000_200),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=first_run,
        timezone_mode="utc",
    )
    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=second_run,
        timezone_mode="utc",
    )

    subject_dir = output_dir / "topic"
    md_file = _only_md_file(subject_dir)
    assert md_file.name == _range_filename(1_700_000_200)
    content = md_file.read_text(encoding="utf-8")
    assert "- Message-ID: 2" in content
    assert "- Message-ID: 1" not in content


def test_export_all_keeps_single_subject_file_for_large_time_gap(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    first_ts = 1_700_000_000
    second_ts = 1_700_000_000 + 31 * 24 * 3600
    source = FakeMailSource(
        mails=(
            _mail("1", "status sync", "a@example.com", ("b@example.com",), first_ts),
            _mail("2", "RE: status sync", "x@example.com", ("y@example.com",), second_ts),
        )
    )

    stats = export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    assert stats.files_written == 1
    subject_dir = output_dir / "status sync"
    md_file = _only_md_file(subject_dir)
    assert md_file.name == _range_filename(first_ts, second_ts)


def test_export_all_never_creates_part_suffixed_subject_dirs(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    source = FakeMailSource(
        mails=(
            _mail("1", "Topic", "a@example.com", ("b@example.com",), 1_700_000_000),
            _mail("2", "RE: Topic", "x@example.com", ("y@example.com",), 1_700_000_200),
            _mail("3", "[EXTERNAL] FW: Topic", "m@example.com", ("n@example.com",), 1_700_000_400),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=source,
        timezone_mode="utc",
    )

    subject_dir = output_dir / "topic"
    md_file = _only_md_file(subject_dir)
    assert md_file.name == _range_filename(1_700_000_000, 1_700_000_200, 1_700_000_400)
    assert list(output_dir.glob("*__part*")) == []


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
    assert index.message_ids_for_group("topic") == ("1",)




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




def test_export_all_keeps_blank_line_after_date_headers_out_of_body(tmp_path: Path):
    output_dir = tmp_path / "out"
    state_path = tmp_path / "state" / "state.json"
    index_path = tmp_path / "state" / "attachment-index.json"
    first_source = FakeMailSource(
        mails=(
            _mail(
                "2",
                "RE: Topic",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "Sent: 2026年4月16日\n"
                    "17:06\n\n"
                    "To: leng@example.com\n"
                    "Subject: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )
    second_source = FakeMailSource(
        mails=(
            _mail(
                "3",
                "RE: Topic 2",
                "b@example.com",
                ("a@example.com",),
                _ts("2026-04-22"),
                body_text=(
                    "Latest update\n\n"
                    "-----Original Message-----\n"
                    "发送时间: Thursday, April 16, 2026 5:27 PM\n\n"
                    "收件人: leng@example.com\n"
                    "主题: Topic\n\n"
                    "Old content"
                ),
            ),
        )
    )

    export_all(
        output_dir=output_dir,
        state_path=state_path,
        index_path=index_path,
        source=first_source,
        timezone_mode="utc",
    )
    first_content = _only_md_file(output_dir / "topic").read_text(encoding="utf-8")

    assert "- Mail count: 2" in first_content
    assert "### Body\nTo: leng@example.com" not in first_content
    assert "### Body\nSent: 2026年4月16日" not in first_content
    assert "Old content" in first_content

    export_all(
        output_dir=output_dir,
        state_path=tmp_path / "state2" / "state.json",
        index_path=tmp_path / "state2" / "attachment-index.json",
        source=second_source,
        timezone_mode="utc",
    )
    second_content = _only_md_file(output_dir / "topic 2").read_text(encoding="utf-8")

    assert "- Mail count: 2" in second_content
    assert "### Body\n收件人: leng@example.com" not in second_content
    assert "### Body\n发送时间: Thursday, April 16, 2026 5:27 PM" not in second_content
    assert "Old content" in second_content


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

    subject_dir = output_dir / "topic"
    md_file = _only_md_file(subject_dir)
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
    subject_dir = relative_output / "topic"
    md_file = _only_md_file(subject_dir)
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
    subject_dir = output_dir / "topic"
    md_file = _only_md_file(subject_dir)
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

    subject_dir = output_dir / "very long topic"
    md_file = _only_md_file(subject_dir)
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

        def glob(self, _pattern):
            return ()

    class _BrokenOutputDir:
        def __truediv__(self, _name):
            return _BrokenDateDir()

        def mkdir(self, *args, **kwargs):
            return None

    with pytest.raises(OSError):
        export_all(
            output_dir=_BrokenOutputDir(),
            state_path=state_path,
            index_path=index_path,
            source=source,
            timezone_mode="utc",
        )

    store = AttachmentIndex(index_path)
    assert store.message_ids_for_group("topic") == ()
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
