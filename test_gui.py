"""Tests for GUI components (non-interactive)."""

import os
import queue
import signal
import sys
from pathlib import Path
from unittest.mock import Mock, patch

import pytest

pytest.importorskip("tkinter", reason="tkinter not available")
pytest.importorskip("tkcalendar", reason="tkcalendar not available")

from gui.worker import (
    CompleteMessage,
    ExportWorker,
    ProgressMessage,
    _normalize_source_input,
    _stats_from_payload,
    _worker_entry_command,
    _ProgressSnapshot,
    _build_worker_argv,
)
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


    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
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

    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
    def test_date_entries_use_tkcalendar_and_start_blank(self):
        import tkinter as tk
        from tkcalendar import DateEntry
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning"):
            app = Msg2mdApp(root)

        try:
            assert isinstance(app._entry_since, DateEntry)
            assert isinstance(app._entry_until, DateEntry)
            assert int(app._entry_since.cget("width")) >= 16
            assert int(app._entry_until.cget("width")) >= 16
            assert app._var_since.get() == ""
            assert app._var_until.get() == ""
        finally:
            root.destroy()

    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
    def test_validate_inputs_accepts_typed_dates_from_date_entries(self, tmp_path: Path):
        import tkinter as tk
        from gui.app import Msg2mdApp

        root = tk.Tk()
        root.withdraw()
        with patch("gui.app.messagebox.showwarning"):
            app = Msg2mdApp(root)

        try:
            app._var_output.set(str(tmp_path / "out"))
            app._var_since.set("2026-01-02")
            app._var_until.set("2026-01-03")

            result = app._validate_inputs()

            assert result[5] is not None
            assert result[6] is not None
        finally:
            root.destroy()

    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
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

    @pytest.mark.skipif(
        os.name != "nt" and not os.environ.get("DISPLAY") and not os.environ.get("WAYLAND_DISPLAY"),
        reason="display server not available",
    )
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

    def test_worker_entry_command_uses_main_script_when_not_frozen(self, monkeypatch):
        monkeypatch.setattr(sys, "frozen", False, raising=False)

        command = _worker_entry_command()

        assert command[-1] == "export-worker"
        assert Path(command[0]).name == Path(sys.executable).name
        assert Path(command[1]).name == "main.py"
        assert Path(command[1]).is_absolute()

    def test_worker_entry_command_uses_executable_when_frozen(self, monkeypatch, tmp_path: Path):
        exe_path = tmp_path / "msg2md-gui.exe"
        exe_path.write_text("x", encoding="utf-8")
        monkeypatch.setattr(sys, "frozen", True, raising=False)
        monkeypatch.setattr(sys, "executable", str(exe_path), raising=False)

        command = _worker_entry_command()

        assert command == [str(exe_path.resolve()), "export-worker"]

    def test_build_worker_argv_uses_worker_command_shape(self, tmp_path: Path):
        progress_q = queue.Queue(maxsize=100)
        complete_q = queue.Queue(maxsize=1)
        worker = ExportWorker(
            output_dir=tmp_path / "out",
            state_path=tmp_path / "state.json",
            index_path=tmp_path / "index.json",
            source_name="pst",
            input_path=tmp_path / "archive.pst",
            since_ts=123,
            until_ts=456,
            folders=("Inbox", "Archive"),
            include_subfolders=False,
            timezone_mode="utc",
            with_attachments=True,
            export_mode="overwrite",
            use_streaming=True,
            batch_size=25,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        argv = _build_worker_argv(worker._request)

        assert argv[:3] == ["export-worker", "--output", str(tmp_path / "out")]
        assert "--input" in argv
        assert "--since-ts" in argv
        assert "--until-ts" in argv
        assert "--folders" in argv
        assert "--no-include-subfolders" in argv
        assert "--with-attachments" in argv
        assert "--streaming" in argv

    def test_run_in_process_worker_collects_completion(self, monkeypatch, tmp_path: Path):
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        monkeypatch.setattr(sys, "frozen", True, raising=False)

        def _fake_run_export_worker(args):
            print(
                '{"type":"progress","total":2,"processed":1,"current_subject":"Subject","message":"Working","determinate":true}'
            )
            print(
                '{"type":"complete","status":"completed","stats":{"total_mails":2,"total_exported":1,"total_skipped":1,"total_files_written":1,"total_attachments_downloaded":0,"total_elapsed_seconds":0.1,"failed_batches":[],"stopped":false},"error":null}'
            )
            return 0

        monkeypatch.setattr("gui.worker._run_export_worker", _fake_run_export_worker)

        complete = worker._run_in_process_worker(worker._request)
        progress = progress_q.get_nowait()

        assert progress.processed == 1
        assert progress.message == "Working"
        assert complete.status == "completed"
        assert complete.stats is not None
        assert complete.stats.total_exported == 1

    def test_run_in_process_worker_maps_stopped_to_force_stopped(self, monkeypatch, tmp_path: Path):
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        monkeypatch.setattr(sys, "frozen", True, raising=False)

        def _fake_run_export_worker(args):
            worker.force_stop()
            print(
                '{"type":"complete","status":"stopped","stats":{"total_mails":4,"total_exported":2,"total_skipped":0,"total_files_written":1,"total_attachments_downloaded":0,"total_elapsed_seconds":0.2,"failed_batches":[],"stopped":true},"error":null}'
            )
            return 0

        monkeypatch.setattr("gui.worker._run_export_worker", _fake_run_export_worker)

        complete = worker._run_in_process_worker(worker._request)

        assert complete.status == "force_stopped"
        assert complete.error is None
        assert complete.stats is not None
        assert complete.stats.stopped is True

    def test_normalize_complete_message_marks_completed_stop_as_stopped(self, tmp_path: Path):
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )
        worker.stop()
        stats = StreamingExportStats(
            total_mails=5,
            total_exported=3,
            total_skipped=1,
            total_files_written=2,
            total_attachments_downloaded=0,
            total_elapsed_seconds=0.2,
            failed_batches=(),
            stopped=False,
        )

        complete = worker._normalize_complete_message(CompleteMessage(status="completed", stats=stats, error=None))

        assert complete.status == "stopped"
        assert complete.stats is not None
        assert complete.stats.stopped is True
        assert complete.error is None

    def test_enqueue_progress_replaces_stale_entry_when_queue_is_full(self, tmp_path: Path):
        progress_q = queue.Queue(maxsize=1)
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )
        progress_q.put_nowait(ProgressMessage(total=1, processed=1, current_subject="old", message="old"))

        worker._enqueue_progress(
            {"total": 10, "processed": 9, "current_subject": "new", "message": "latest", "determinate": True}
        )

        progress = progress_q.get_nowait()
        assert progress.current_subject == "new"
        assert progress.message == "latest"
        assert progress.processed == 9

    def test_run_normalizes_completed_result_to_stopped_after_stop(self, monkeypatch, tmp_path: Path):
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        def _fake_run_in_process_worker(request):
            worker.stop()
            return CompleteMessage(
                status="completed",
                stats=StreamingExportStats(
                    total_mails=5,
                    total_exported=3,
                    total_skipped=1,
                    total_files_written=2,
                    total_attachments_downloaded=0,
                    total_elapsed_seconds=0.2,
                    failed_batches=(),
                    stopped=False,
                ),
                error=None,
            )

        monkeypatch.setattr(sys, "frozen", True, raising=False)
        monkeypatch.setattr(worker, "_run_in_process_worker", _fake_run_in_process_worker)

        worker.run()
        complete = complete_q.get_nowait()

        assert complete.status == "stopped"
        assert complete.stats is not None
        assert complete.stats.stopped is True
        assert complete.error is None

    def test_run_normalizes_completed_result_to_force_stopped_after_force_stop(self, monkeypatch, tmp_path: Path):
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )

        def _fake_run_in_process_worker(request):
            worker.force_stop()
            return CompleteMessage(
                status="completed",
                stats=StreamingExportStats(
                    total_mails=5,
                    total_exported=3,
                    total_skipped=1,
                    total_files_written=2,
                    total_attachments_downloaded=0,
                    total_elapsed_seconds=0.2,
                    failed_batches=(),
                    stopped=False,
                ),
                error=None,
            )

        monkeypatch.setattr(sys, "frozen", True, raising=False)
        monkeypatch.setattr(worker, "_run_in_process_worker", _fake_run_in_process_worker)

        worker.run()
        complete = complete_q.get_nowait()

        assert complete.status == "force_stopped"
        assert complete.stats is not None
        assert complete.stats.stopped is True
        assert complete.error is None

    def test_run_reports_latest_progress_when_queue_is_full(self, monkeypatch, tmp_path: Path):
        progress_q = queue.Queue(maxsize=1)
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
            use_streaming=False,
            batch_size=50,
            progress_queue=progress_q,
            complete_queue=complete_q,
        )
        progress_q.put_nowait(ProgressMessage(total=1, processed=1, current_subject="old", message="old"))

        def _fake_collect_child_messages(process):
            worker._enqueue_progress(
                {
                    "total": 10,
                    "processed": 9,
                    "current_subject": "new",
                    "message": "latest",
                    "determinate": True,
                }
            )
            return CompleteMessage(status="completed", stats=None, error=None)

        process = Mock()
        monkeypatch.setattr(sys, "frozen", False, raising=False)
        monkeypatch.setattr(worker, "_spawn_export_process", lambda request: process)
        monkeypatch.setattr(worker, "_collect_child_messages", _fake_collect_child_messages)

        worker.run()
        progress = progress_q.get_nowait()
        complete = complete_q.get_nowait()

        assert progress.current_subject == "new"
        assert progress.message == "latest"
        assert progress.processed == 9
        assert complete.status == "completed"

    def test_gui_launcher_is_thin_entrypoint(self):
        launcher_text = Path("gui_launcher.py").read_text(encoding="utf-8")
        release_launcher_text = Path("release_bundle/gui_launcher.py").read_text(encoding="utf-8")

        assert "sys.path.insert" not in launcher_text
        assert "sys.path.insert" not in release_launcher_text
        assert "run_gui()" in launcher_text
        assert "run_gui()" in release_launcher_text

    def test_set_progress_mode_starts_indeterminate_bar(self):
        from gui.app import Msg2mdApp

        bar = Mock()
        app = object.__new__(Msg2mdApp)
        app._progress_popup_bar = bar
        app._progress_mode = "determinate"

        Msg2mdApp._set_progress_mode(app, "indeterminate")

        bar.stop.assert_called_once()
        bar.configure.assert_called_once_with(mode="indeterminate")
        bar.start.assert_called_once_with(10)
        assert app._progress_mode == "indeterminate"

    def test_set_progress_mode_stops_animation_for_determinate_bar(self):
        from gui.app import Msg2mdApp

        bar = Mock()
        app = object.__new__(Msg2mdApp)
        app._progress_popup_bar = bar
        app._progress_mode = "indeterminate"

        Msg2mdApp._set_progress_mode(app, "determinate")

        bar.stop.assert_called_once()
        bar.configure.assert_called_once_with(mode="determinate")
        bar.start.assert_not_called()
        assert app._progress_mode == "determinate"

    def test_format_progress_detail_includes_counts_and_percent(self):
        from gui.app import Msg2mdApp

        app = object.__new__(Msg2mdApp)

        detail = Msg2mdApp._format_progress_detail(app, 25, 100, determinate=True)

        assert detail == "Progress: 25 / 100 (25%)"

    def test_format_progress_detail_shows_processed_count_without_total(self):
        from gui.app import Msg2mdApp

        app = object.__new__(Msg2mdApp)

        detail = Msg2mdApp._format_progress_detail(app, 7, 0, determinate=False)

        assert detail == "Processed: 7"

    def test_format_progress_detail_shows_waiting_before_first_update(self):
        from gui.app import Msg2mdApp

        app = object.__new__(Msg2mdApp)

        detail = Msg2mdApp._format_progress_detail(app, 0, 0, determinate=False)

        assert detail == "Progress: waiting for first update"

    def test_format_picker_date_returns_yyyy_mm_dd(self):
        from gui.app import Msg2mdApp

        app = object.__new__(Msg2mdApp)

        assert Msg2mdApp._format_picker_date(app, 2026, 5, 18) == "2026-05-18"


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

    def test_spawn_export_process_hides_console_on_windows(self, monkeypatch, tmp_path: Path):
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
        captured = {}

        monkeypatch.setattr("os.name", "nt")
        monkeypatch.setattr("subprocess.CREATE_NO_WINDOW", 0x08000000, raising=False)

        def _fake_popen(command, **kwargs):
            captured["command"] = command
            captured["kwargs"] = kwargs
            return Mock()

        monkeypatch.setattr("subprocess.Popen", _fake_popen)

        worker._spawn_export_process(worker._request)

        assert captured["kwargs"]["creationflags"] == 0x08000000
        assert captured["command"][0]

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
        worker._last_progress = _ProgressSnapshot(total=12, processed=5)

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
        assert complete.stats.total_mails == 12
        assert complete.stats.total_exported == 5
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
            '{"type":"progress","total":0,"processed":0,"current_subject":"Topic","message":"Working","determinate":false}\n',
            '{"type":"complete","status":"completed","stats":{"total_mails":10,"total_exported":8,"total_skipped":2,"total_files_written":1,"total_attachments_downloaded":0,"total_elapsed_seconds":0.4,"failed_batches":[],"stopped":false},"error":null}\n',
        ]
        process = Mock(stdout=stdout, stderr=Mock())

        complete = worker._collect_child_messages(process)
        progress = progress_q.get_nowait()

        assert progress.message == "Working"
        assert progress.processed == 0
        assert progress.determinate is False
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
