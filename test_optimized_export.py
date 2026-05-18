"""Tests for optimized streaming export."""

from datetime import datetime, timezone
from pathlib import Path

import pytest

from main import FakeMailSource, _attachment_export_name
from optimized_export import StreamingExporter
from outlook_client import LocalOutlookClient
from subject_grouper import MailLike


@pytest.fixture
def make_mail():
    def _make(idx, subject="Test"):
        return MailLike(
            message_id=f"msg{idx}",
            subject=subject,
            sender="a@example.com",
            recipients=("b@example.com",),
            sent_ts=datetime(2026, 4, 1, tzinfo=timezone.utc).timestamp() + idx,
            cc_recipients=(),
            attachments=(),
            body_text=f"Body {idx}",
            body_html=f"<p>Body {idx}</p>",
        )
    return _make


class _AttachmentCapableSource(FakeMailSource):
    def __init__(self, mails, names):
        super().__init__(mails)
        self._names = names

    def save_attachments(self, message_id, output_dir):
        names = self._names.get(message_id, ())
        saved = []
        for name in names:
            path = output_dir / name
            path.write_bytes(b"pdf")
            saved.append(path)
        return tuple(saved)


class _RecordingLocalOutlookClient(LocalOutlookClient):
    def __init__(self, mails):
        super().__init__(platform_name="Windows", outlook_app=None)
        self._mails = tuple(mails)
        self.calls = []

    def iter_all_mails(self, folders=None, newest_first=False, include_subfolders=True, since_ts=None, until_ts=None):
        self.calls.append(
            {
                "folders": folders,
                "newest_first": newest_first,
                "include_subfolders": include_subfolders,
                "since_ts": since_ts,
                "until_ts": until_ts,
            }
        )
        return iter(self._mails)

    def save_attachments(self, message_id, output_dir):
        del message_id, output_dir
        return ()


class TestStreamingExporter:
    def test_processes_all_mails_in_single_batch(self, tmp_path, make_mail):
        # Give each mail a different subject so they go into separate groups
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(3))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=10)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )

        assert stats.total_mails == 3
        assert stats.total_exported == 3
        assert stats.total_files_written == 3

    def test_splits_into_multiple_batches(self, tmp_path, make_mail):
        mails = tuple(make_mail(i) for i in range(5))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=2)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )

        assert stats.total_mails == 5
        assert stats.total_exported == 5

    def test_uses_newest_first_when_source_supports_it(self, tmp_path, make_mail):
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(3))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"
        source = _RecordingLocalOutlookClient(mails)

        exporter = StreamingExporter(batch_size=2)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=source,
        )

        assert stats.total_exported == 3
        assert source.calls == [
            {
                "folders": None,
                "newest_first": True,
                "include_subfolders": True,
                "since_ts": None,
                "until_ts": None,
            }
        ]

    def test_passes_date_filters_to_outlook_source(self, tmp_path, make_mail):
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(2))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"
        source = _RecordingLocalOutlookClient(mails)
        since_ts = int(datetime(2026, 5, 1, tzinfo=timezone.utc).timestamp())
        until_ts = int(datetime(2026, 5, 31, 23, 59, 59, tzinfo=timezone.utc).timestamp())

        exporter = StreamingExporter(batch_size=10)
        exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=source,
            since_ts=since_ts,
            until_ts=until_ts,
        )

        assert source.calls == [
            {
                "folders": None,
                "newest_first": True,
                "include_subfolders": True,
                "since_ts": since_ts,
                "until_ts": until_ts,
            }
        ]

    def test_supports_batch_size_50(self, tmp_path, make_mail):
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(120))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=50)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )

        assert stats.total_mails == 120
        assert stats.total_exported == 120

    def test_respects_state_and_skips_processed(self, tmp_path, make_mail):
        mails = tuple(make_mail(i) for i in range(3))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        # First export
        exporter = StreamingExporter(batch_size=10)
        stats1 = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )
        assert stats1.total_exported == 3

        # Second export - already-processed mails are filtered out before
        # reaching export_all, so total_mails is 0 (not counted as skipped)
        exporter2 = StreamingExporter(batch_size=10)
        stats2 = exporter2.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )
        assert stats2.total_mails == 0
        assert stats2.total_exported == 0
        assert stats2.total_skipped == 0

    def test_streaming_overwrite_mode_rejects_non_incremental_mode(self, tmp_path, make_mail):
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(3))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=10)
        with pytest.raises(ValueError, match="streaming export only supports incremental mode"):
            exporter.export_streaming(
                output_dir=output_dir,
                state_path=state_path,
                index_path=index_path,
                source=FakeMailSource(mails),
                export_mode="overwrite",
            )

    def test_progress_callback_receives_updates(self, tmp_path, make_mail):
        mails = tuple(make_mail(i) for i in range(4))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        calls = []

        def callback(total, processed, current_subject, message):
            calls.append((total, processed, message))

        exporter = StreamingExporter(batch_size=2)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
            progress_callback=callback,
        )

        assert stats.total_mails == 4
        assert len(calls) >= 4
        assert all(total == 0 for total, _, _ in calls)
        assert any(processed == 0 for _, processed, message in calls if "Processing batch" in message)
        assert any(processed == 4 for _, processed, message in calls if "complete" in message)
        assert any("Scanning Outlook..." in message for _, _, message in calls)
        assert any("Prepared batch" in message for _, _, message in calls)
        assert any("Processing batch" in message for _, _, message in calls)
        assert any("Batch" in message and "complete" in message for _, _, message in calls)

    def test_partial_stop_stats_remain_consistent(self, monkeypatch, tmp_path, make_mail):
        mails = tuple(make_mail(i, subject=f"Subject {i}") for i in range(4))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=2)
        original_export_all = __import__("optimized_export").export_all
        call_count = {"value": 0}

        def _fake_export_all(**kwargs):
            call_count["value"] += 1
            stats = original_export_all(**kwargs)
            exporter.stop()
            return stats

        monkeypatch.setattr("optimized_export.export_all", _fake_export_all)

        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )

        assert call_count["value"] == 1
        assert stats.stopped is True
        assert stats.total_mails == stats.total_exported + stats.total_skipped
        assert stats.total_mails > 0

    def test_stop_halts_after_current_batch(self, tmp_path, make_mail):
        mails = tuple(make_mail(i) for i in range(100))
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        exporter = StreamingExporter(batch_size=10)
        exporter.stop()  # Stop before starting

        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
        )

        # Should process 0 batches because stop was called before start
        assert stats.total_mails == 0
        assert stats.stopped is True

    def test_streaming_with_attachments_exports_files(self, tmp_path, make_mail):
        mail = make_mail(1, subject="With Attachment")
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        attachment_name = "invoice.pdf"

        source = _AttachmentCapableSource(
            mails=(mail,),
            names={mail.message_id: (attachment_name,)},
        )

        exporter = StreamingExporter(batch_size=10)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=source,
            with_attachments=True,
        )

        expected_name = _attachment_export_name(mail.message_id, attachment_name)
        exported_attachment_paths = tuple(output_dir.rglob(expected_name))

        assert stats.total_exported == 1
        assert stats.total_attachments_downloaded == 1
        assert len(exported_attachment_paths) == 1
        assert exported_attachment_paths[0].is_file()

    def test_respects_date_filters(self, tmp_path, make_mail):
        early = make_mail(0)
        late = MailLike(
            message_id="msg1",
            subject="Late",
            sender="a@example.com",
            recipients=("b@example.com",),
            sent_ts=datetime(2026, 6, 1, tzinfo=timezone.utc).timestamp(),
            cc_recipients=(),
            attachments=(),
            body_text="Late",
            body_html="<p>Late</p>",
        )
        mails = (early, late)
        output_dir = tmp_path / "out"
        state_path = tmp_path / "state.json"
        index_path = tmp_path / "index.json"

        since_ts = int(datetime(2026, 5, 1, tzinfo=timezone.utc).timestamp())

        exporter = StreamingExporter(batch_size=10)
        stats = exporter.export_streaming(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source=FakeMailSource(mails),
            since_ts=since_ts,
        )

        assert stats.total_mails == 1
        assert stats.total_exported == 1
