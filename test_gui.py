"""Tests for GUI components (non-interactive)."""

import queue
from pathlib import Path

import pytest

from gui.worker import CompleteMessage, ExportWorker, ProgressMessage
from optimized_export import StreamingExportStats


class TestExportWorker:
    def test_worker_queues_are_initialized(self):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)

        worker = ExportWorker(
            output_dir=Path("/tmp/out"),
            state_path=Path("/tmp/state.json"),
            index_path=Path("/tmp/index.json"),
            since_ts=None,
            until_ts=None,
            folders=None,
            timezone_mode="local",
            with_attachments=False,
            use_streaming=True,
            batch_size=100,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        assert worker._progress_queue is progress_q
        assert worker._complete_queue is complete_q
        assert not worker.is_alive()


class TestProgressMessage:
    def test_progress_message_fields(self):
        msg = ProgressMessage(
            total=100,
            processed=50,
            current_subject="Test Subject",
            message="Processing...",
            determinate=True,
        )
        assert msg.total == 100
        assert msg.processed == 50
        assert msg.current_subject == "Test Subject"
        assert msg.message == "Processing..."
        assert msg.determinate is True


class TestCompleteMessage:
    def test_complete_with_stats(self):
        stats = StreamingExportStats(
            total_mails=10,
            total_exported=10,
            total_skipped=0,
            total_files_written=5,
            total_attachments_downloaded=0,
            total_elapsed_seconds=1.0,
            failed_batches=(),
        )
        msg = CompleteMessage(stats=stats, error=None)
        assert msg.stats == stats
        assert msg.error is None

    def test_complete_with_error(self):
        msg = CompleteMessage(stats=None, error="Something failed")
        assert msg.stats is None
        assert msg.error == "Something failed"
