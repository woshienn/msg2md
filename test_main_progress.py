"""Tests for progress callback in export_all()."""

from datetime import datetime, timezone
from pathlib import Path

import pytest

from main import ExportStats, FakeMailSource, export_all
from subject_grouper import AttachmentMeta, MailLike


@pytest.fixture
def fake_mail():
    return MailLike(
        message_id="msg1",
        subject="Test Subject",
        sender="a@example.com",
        recipients=("b@example.com",),
        sent_ts=datetime(2026, 4, 1, tzinfo=timezone.utc).timestamp(),
        cc_recipients=(),
        attachments=(),
        body_text="Hello",
        body_html="<p>Hello</p>",
    )


@pytest.fixture
def fake_mails(fake_mail):
    return (
        fake_mail,
        MailLike(
            message_id="msg2",
            subject="Another Subject",
            sender="c@example.com",
            recipients=("d@example.com",),
            sent_ts=datetime(2026, 4, 2, tzinfo=timezone.utc).timestamp(),
            cc_recipients=(),
            attachments=(),
            body_text="World",
            body_html="<p>World</p>",
        ),
    )


@pytest.fixture
def progress_calls():
    return []


@pytest.fixture
def progress_callback(progress_calls):
    def _callback(total, processed, current_subject, message):
        progress_calls.append({
            "total": total,
            "processed": processed,
            "current_subject": current_subject,
            "message": message,
        })
    return _callback


class TestExportAllProgress:
    def test_calls_progress_for_each_group(self, tmp_path, fake_mails, progress_callback, progress_calls):
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        stats = export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(fake_mails),
            progress_callback=progress_callback,
        )

        assert stats.exported == 2
        # Should have 2 group progress calls + 1 completion call
        assert len(progress_calls) == 3

    def test_progress_shows_correct_totals(self, tmp_path, fake_mails, progress_callback, progress_calls):
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(fake_mails),
            progress_callback=progress_callback,
        )

        # First call: processing first group (0 processed, total=2)
        assert progress_calls[0]["total"] == 2
        assert progress_calls[0]["processed"] == 0
        assert progress_calls[0]["current_subject"] != ""

        # Second call: processing second group (1 processed, total=2)
        assert progress_calls[1]["total"] == 2
        assert progress_calls[1]["processed"] == 1

        # Third call: completion (2 processed, total=2)
        assert progress_calls[2]["total"] == 2
        assert progress_calls[2]["processed"] == 2
        assert "complete" in progress_calls[2]["message"].lower()

    def test_no_progress_calls_when_callback_none(self, tmp_path, fake_mail):
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        # Should not raise, should work normally
        stats = export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource((fake_mail,)),
            progress_callback=None,
        )

        assert stats.exported == 1

    def test_progress_callback_failure_does_not_abort_export(self, tmp_path, fake_mail):
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        call_count = 0

        def broken_callback(total, processed, current_subject, message):
            nonlocal call_count
            del total, processed, current_subject, message
            call_count += 1
            raise RuntimeError("boom")

        stats = export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource((fake_mail,)),
            progress_callback=broken_callback,
        )

        assert call_count >= 1
        assert stats.exported == 1
        assert (output_dir / "test subject").exists()

    def test_progress_skips_already_processed(self, tmp_path, fake_mails, progress_callback, progress_calls):
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        # First export - processes all
        export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(fake_mails),
            progress_callback=progress_callback,
        )
        assert len(progress_calls) == 3

        # Second export - nothing new, still calls completion
        progress_calls.clear()
        stats = export_all(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(fake_mails),
            progress_callback=progress_callback,
        )

        assert stats.exported == 0
        assert stats.skipped == 2
        # Completion is still called even with no groups
        assert len(progress_calls) == 1
        assert "complete" in progress_calls[0]["message"].lower()
