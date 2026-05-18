"""Tests for GUI components (non-interactive)."""

import os
import queue
import signal
from pathlib import Path
from unittest.mock import Mock, patch

import pytest

pytest.importorskip("tkinter", reason="tkinter not available")

from gui.worker import CompleteMessage, ExportWorker, ProgressMessage, _normalize_source_input, _stats_from_payload
from optimized_export import StreamingExportStats


class TestGuiLayout:
    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
    def test_gui_builds_scrollable_content_and_fixed_status_bar(self):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning"):
            app = Msg2mdApp(root)

        try:
            assert app._scroll_canvas is not None
            assert app._scroll_content is not None
            assert app._scroll_window_id is not None
            assert app._status_bar.master is root
            assert app._scroll_content.master is app._scroll_canvas
            assert app._var_export_mode.get() == "incremental"
            assert str(app._btn_force_stop.cget("state")) == "disabled"
            assert app._progress_popup is None
        finally:
            root.destroy()


    def test_folder_filter_is_disabled_for_msg_and_pst_sources(self):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning"):
            app = Msg2mdApp(root)

        try:
            assert str(app._text_folders.cget("state")) == "normal"
            app._var_source.set("msg")
            app._update_source_controls()
            assert str(app._text_folders.cget("state")) == "disabled"
            app._var_source.set("pst")
            app._update_source_controls()
            assert str(app._text_folders.cget("state")) == "disabled"
            app._var_source.set("outlook")
            app._update_source_controls()
            assert str(app._text_folders.cget("state")) == "normal"
        finally:
            root.destroy()

    def test_show_progress_popup_creates_widgets(self):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning"):
            app = Msg2mdApp(root)

        try:
            app._show_progress_popup()

            assert app._progress_popup is not None
            assert app._progress_popup.title() == "Export Progress"
            assert app._progress_popup_status is not None
            assert app._progress_popup_bar is not None
            assert app._progress_popup_log is not None
            assert app._progress_popup_close_button is not None
        finally:
            if app._progress_popup is not None:
                app._progress_popup.destroy()
            root.destroy()

    def test_close_progress_popup_is_blocked_while_running(self):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning") as showwarning:
            app = Msg2mdApp(root)

        try:
            app._show_progress_popup()
            app._worker = Mock()
            app._close_progress_popup()

            assert app._progress_popup is not None
            showwarning.assert_called_once()
        finally:
            app._worker = None
            if app._progress_popup is not None:
                app._progress_popup.destroy()
            root.destroy()



    def test_build_automation_export_args_with_all_options(self):
        from gui.app import Msg2mdApp

        args = Msg2mdApp._build_automation_export_args(
            object(),
            output_dir=Path("C:/msg2md/md"),
            state_path=Path("C:/msg2md/md/state/state.json"),
            index_path=Path("C:/msg2md/md/state/attachment-index.json"),
            source_name="pst",
            input_path=Path("C:/archives/a.pst"),
            timezone_mode="utc",
            export_mode="overwrite",
            use_streaming=True,
            with_attachments=True,
            batch_size=80,
            since_text="2026-01-01",
            until_text="2026-01-31",
            folders=("Inbox", "Archive/2026"),
        )

        assert "export" in args
        assert "--output C:/msg2md/md" in args
        assert "--state C:/msg2md/md/state/state.json" in args
        assert "--index C:/msg2md/md/state/attachment-index.json" in args
        assert "--source pst" in args
        assert "--input C:/archives/a.pst" in args
        assert "--timezone utc" in args
        assert "--export-mode overwrite" in args
        assert "--streaming" in args
        assert "--batch-size 80" in args
        assert "--with-attachments" in args
        assert "--since 2026-01-01" in args
        assert "--until 2026-01-31" in args
        assert "--folders Inbox Archive/2026" in args

    def test_build_automation_export_args_without_optional_fields(self):
        from gui.app import Msg2mdApp

        args = Msg2mdApp._build_automation_export_args(
            object(),
            output_dir=Path("C:/msg2md/md"),
            state_path=Path("C:/msg2md/md/state/state.json"),
            index_path=Path("C:/msg2md/md/state/attachment-index.json"),
            source_name="outlook",
            input_path=None,
            timezone_mode="local",
            export_mode="incremental",
            use_streaming=False,
            with_attachments=False,
            batch_size=50,
            since_text="",
            until_text="",
            folders=None,
        )

        assert "--input" not in args
        assert "--streaming" not in args
        assert "--batch-size" not in args
        assert "--with-attachments" not in args
        assert "--since" not in args
        assert "--until" not in args
        assert "--folders" not in args

    def test_outlook_source_ignores_blank_input(self):
        source_name, input_path = _normalize_source_input("outlook", "   ")

        assert source_name == "outlook"
        assert input_path is None

    def test_msg_source_requires_input(self):
        with pytest.raises(ValueError, match="Input path is required"):
            _normalize_source_input("msg", "")

    def test_msg_source_returns_path(self):
        source_name, input_path = _normalize_source_input("msg", " ./sample.msg ")

        assert source_name == "msg"
        assert input_path == Path("sample.msg")

    def test_pst_source_requires_input(self):
        with pytest.raises(ValueError, match="Input path is required"):
            _normalize_source_input("pst", "")

    def test_invalid_source_is_rejected(self):
        with pytest.raises(ValueError, match="Unsupported source"):
            _normalize_source_input("imap", "archive.pst")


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
        msg = CompleteMessage(status="completed", stats=stats, error=None)
        assert msg.status == "completed"
        assert msg.stats == stats
        assert msg.error is None

    def test_complete_with_stopped_status(self):
        stats = StreamingExportStats(
            total_mails=3,
            total_exported=2,
            total_skipped=0,
            total_files_written=1,
            total_attachments_downloaded=0,
            total_elapsed_seconds=0.5,
            failed_batches=(),
            stopped=True,
        )
        msg = CompleteMessage(status="stopped", stats=stats, error=None)
        assert msg.status == "stopped"
        assert msg.stats == stats
        assert msg.error is None

    def test_complete_with_error(self):
        msg = CompleteMessage(status="failed", stats=None, error="Something failed")
        assert msg.status == "failed"
        assert msg.stats is None
        assert msg.error == "Something failed"


class TestImmediateForceStop:
    def test_force_stop_terminates_running_process(self, monkeypatch, tmp_path: Path):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)
        worker = ExportWorker(
            output_dir=tmp_path / "out",
            state_path=tmp_path / "state.json",
            index_path=tmp_path / "index.json",
            source_name="outlook",
            input_path=None,
            since_ts=None,
            until_ts=None,
            folders=None,
            include_subfolders=True,
            timezone_mode="local",
            with_attachments=False,
            export_mode="incremental",
            use_streaming=True,
            batch_size=100,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        process = Mock()
        process.poll.return_value = None
        worker._process = process

        monkeypatch.setattr("os.name", "posix")
        worker.force_stop()

        process.terminate.assert_not_called()
        process.send_signal.assert_called_once_with(signal.SIGKILL)
        assert worker._force_stopped.is_set()
        assert worker._stopped.is_set()

    def test_collect_child_messages_returns_force_stopped_after_kill(self, tmp_path: Path):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)
        worker = ExportWorker(
            output_dir=tmp_path / "out",
            state_path=tmp_path / "state.json",
            index_path=tmp_path / "index.json",
            source_name="outlook",
            input_path=None,
            since_ts=None,
            until_ts=None,
            folders=None,
            include_subfolders=True,
            timezone_mode="local",
            with_attachments=False,
            export_mode="incremental",
            use_streaming=True,
            batch_size=100,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )
        worker._force_stopped.set()

        stdout = Mock()
        stdout.readline.side_effect = [""]
        stderr = Mock()
        stderr.readlines.return_value = []
        process = Mock(stdout=stdout, stderr=stderr)
        process.wait.return_value = -9

        complete = worker._collect_child_messages(process)

        assert complete.status == "force_stopped"
        assert complete.error is None
        assert complete.stats is not None
        assert complete.stats.stopped is True

    def test_collect_child_messages_enqueues_progress_and_completion(self, tmp_path: Path):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)
        worker = ExportWorker(
            output_dir=tmp_path / "out",
            state_path=tmp_path / "state.json",
            index_path=tmp_path / "index.json",
            source_name="outlook",
            input_path=None,
            since_ts=None,
            until_ts=None,
            folders=None,
            include_subfolders=True,
            timezone_mode="local",
            with_attachments=False,
            export_mode="incremental",
            use_streaming=True,
            batch_size=100,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        stdout = Mock()
        stdout.readline.side_effect = [
            '{"type":"progress","total":10,"processed":4,"current_subject":"Topic","message":"Working","determinate":true}\n',
            '{"type":"complete","status":"completed","stats":{"total_mails":10,"total_exported":8,"total_skipped":2,"total_files_written":1,"total_attachments_downloaded":0,"total_elapsed_seconds":0.4,"failed_batches":[],"stopped":false},"error":null}\n',
        ]
        process = Mock(stdout=stdout, stderr=Mock())

        complete = worker._collect_child_messages(process)
        progress = progress_q.get_nowait()

        assert progress.message == "Working"
        assert progress.processed == 4
        assert complete.status == "completed"
        assert complete.stats is not None
        assert complete.stats.total_exported == 8

    def test_stats_from_payload_returns_none_for_invalid_payload(self):
        assert _stats_from_payload(None) is None
        assert _stats_from_payload("bad") is None

    def test_publish_complete_message_replaces_stale_entry(self, tmp_path: Path):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)
        worker = ExportWorker(
            output_dir=tmp_path / "out",
            state_path=tmp_path / "state.json",
            index_path=tmp_path / "index.json",
            source_name="outlook",
            input_path=None,
            since_ts=None,
            until_ts=None,
            folders=None,
            include_subfolders=True,
            timezone_mode="local",
            with_attachments=False,
            export_mode="incremental",
            use_streaming=True,
            batch_size=100,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )
        complete_q.put_nowait(CompleteMessage(status="completed", stats=None, error="old"))
        latest = CompleteMessage(status="force_stopped", stats=None, error=None)

        worker._publish_complete_message(latest)

        assert complete_q.qsize() == 1
        assert complete_q.get_nowait() == latest

    def test_handle_completion_reports_force_stopped(self):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning") as showwarning, patch("gui.app.messagebox.showerror"), patch(
            "gui.app.messagebox.showinfo"
        ):
            app = Msg2mdApp(root)

        try:
            stats = StreamingExportStats(
                total_mails=3,
                total_exported=1,
                total_skipped=0,
                total_files_written=1,
                total_attachments_downloaded=0,
                total_elapsed_seconds=0.2,
                failed_batches=(),
                stopped=True,
            )
            app._handle_completion(CompleteMessage(status="force_stopped", stats=stats, error=None))

            assert app._var_progress.get() == "Export force-stopped"
            assert str(app._btn_stop.cget("state")) == "disabled"
            assert str(app._btn_force_stop.cget("state")) == "disabled"
            showwarning.assert_called_once()
        finally:
            root.destroy()
