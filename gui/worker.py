"""Background worker thread for email export operations.

Runs export supervision in a separate thread to keep the GUI responsive.
Uses a queue for thread-safe communication back to the GUI.
"""

from __future__ import annotations

import json
import logging
import os
import queue
import signal
import subprocess
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import TextIO, Tuple

from main import ExportMode, _build_parser, _run_export_worker
from optimized_export import StreamingExportStats

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ProgressMessage:
    total: int
    processed: int
    current_subject: str
    message: str
    determinate: bool = True


@dataclass(frozen=True)
class CompleteMessage:
    status: str
    stats: StreamingExportStats | None
    error: str | None


@dataclass(frozen=True)
class ExportRequest:
    output_dir: Path
    state_path: Path
    index_path: Path
    source_name: str
    input_path: Path | None
    since_ts: int | None
    until_ts: int | None
    folders: Tuple[str, ...] | None
    include_subfolders: bool
    timezone_mode: str
    with_attachments: bool
    export_mode: ExportMode
    use_streaming: bool
    batch_size: int


@dataclass(frozen=True)
class _ProgressSnapshot:
    total: int = 0
    processed: int = 0


def _normalize_source_input(source_name: str, input_value: str) -> tuple[str, Path | None]:
    normalized_source = source_name.strip().lower()
    if normalized_source not in {"outlook", "msg", "pst"}:
        raise ValueError(f"Unsupported source: {source_name}")

    raw_input = input_value.strip()
    if normalized_source == "outlook":
        return normalized_source, None
    if not raw_input:
        raise ValueError(f"Input path is required when source is {normalized_source.upper()}")
    return normalized_source, Path(raw_input)


def _worker_entry_command() -> list[str]:
    if getattr(sys, "frozen", False):
        return [str(Path(sys.executable).resolve()), "export-worker"]

    project_root = Path(__file__).resolve().parents[1]
    main_script = project_root / "main.py"
    return [str(Path(sys.executable).resolve()), str(main_script), "export-worker"]


def _build_worker_argv(request: ExportRequest) -> list[str]:
    argv = [
        "export-worker",
        "--output",
        str(request.output_dir),
        "--state",
        str(request.state_path),
        "--index",
        str(request.index_path),
        "--source",
        request.source_name,
        "--timezone",
        request.timezone_mode,
        "--export-mode",
        request.export_mode,
        "--batch-size",
        str(request.batch_size),
    ]
    if request.input_path is not None:
        argv.extend(["--input", str(request.input_path)])
    if request.since_ts is not None:
        argv.extend(["--since-ts", str(request.since_ts)])
    if request.until_ts is not None:
        argv.extend(["--until-ts", str(request.until_ts)])
    if request.folders:
        argv.append("--folders")
        argv.extend(request.folders)
    if request.include_subfolders:
        argv.append("--include-subfolders")
    else:
        argv.append("--no-include-subfolders")
    if request.with_attachments:
        argv.append("--with-attachments")
    if request.use_streaming:
        argv.append("--streaming")
    return argv


class _QueueWriter:
    def __init__(self, output_queue: queue.Queue[str | None]) -> None:
        self._output_queue = output_queue

    def write(self, data: str) -> int:
        if data:
            self._output_queue.put(data)
        return len(data)

    def flush(self) -> None:
        return None


class _QueueReader(TextIO):
    def __init__(self, output_queue: queue.Queue[str | None]) -> None:
        self._output_queue = output_queue
        self._buffer = ""

    def readable(self) -> bool:
        return True

    def readline(self, size: int = -1) -> str:
        while True:
            newline_index = self._buffer.find("\n")
            if newline_index >= 0:
                line = self._buffer[: newline_index + 1]
                self._buffer = self._buffer[newline_index + 1 :]
                if size >= 0 and len(line) > size:
                    self._buffer = line[size:] + self._buffer
                    return line[:size]
                return line

            chunk = self._output_queue.get()
            if chunk is None:
                remainder = self._buffer
                self._buffer = ""
                if size >= 0 and len(remainder) > size:
                    self._buffer = remainder[size:]
                    return remainder[:size]
                return remainder
            self._buffer += chunk


class ExportWorker(threading.Thread):
    """Background thread that supervises a child export process."""

    def __init__(
        self,
        output_dir: Path,
        state_path: Path,
        index_path: Path,
        source_name: str,
        input_path: Path | None,
        since_ts: int | None,
        until_ts: int | None,
        folders: Tuple[str, ...] | None,
        include_subfolders: bool,
        timezone_mode: str,
        with_attachments: bool,
        export_mode: ExportMode,
        use_streaming: bool,
        batch_size: int,
        progress_queue: queue.Queue[ProgressMessage],
        complete_queue: queue.Queue[CompleteMessage],
    ) -> None:
        super().__init__(daemon=True)
        self._request = ExportRequest(
            output_dir=output_dir,
            state_path=state_path,
            index_path=index_path,
            source_name=source_name,
            input_path=input_path,
            since_ts=since_ts,
            until_ts=until_ts,
            folders=folders,
            include_subfolders=include_subfolders,
            timezone_mode=timezone_mode,
            with_attachments=with_attachments,
            export_mode=export_mode,
            use_streaming=use_streaming,
            batch_size=batch_size,
        )
        self._output_dir = output_dir
        self._state_path = state_path
        self._index_path = index_path
        self._source_name = source_name
        self._input_path = input_path
        self._export_mode = export_mode
        self._progress_queue = progress_queue
        self._complete_queue = complete_queue
        self._stopped = threading.Event()
        self._force_stopped = threading.Event()
        self._process: subprocess.Popen[str] | None = None
        self._last_progress = _ProgressSnapshot()

    def stop(self) -> None:
        self._stopped.set()

    def force_stop(self) -> None:
        self._force_stopped.set()
        self._stopped.set()
        process = self._process
        if process is None or process.poll() is not None:
            return
        if os.name == "nt":
            process.kill()
        else:
            process.send_signal(signal.SIGKILL)

    def run(self) -> None:
        try:
            if getattr(sys, "frozen", False):
                complete = self._run_in_process_worker(self._request)
            else:
                self._process = self._spawn_export_process(self._request)
                complete = self._collect_child_messages(self._process)
            complete = self._normalize_complete_message(complete)
        except Exception as exc:
            logger.exception("Export supervision failed")
            complete = CompleteMessage(status="failed", stats=None, error=f"Export failed: {exc}")
        finally:
            self._process = None

        self._publish_complete_message(complete)

    def _publish_complete_message(self, complete: CompleteMessage) -> None:
        while True:
            try:
                self._complete_queue.put_nowait(complete)
                return
            except queue.Full:
                try:
                    self._complete_queue.get_nowait()
                except queue.Empty:
                    time.sleep(0.01)

    def _normalize_complete_message(self, complete: CompleteMessage) -> CompleteMessage:
        if self._force_stopped.is_set():
            return CompleteMessage(status="force_stopped", stats=_stopped_stats(complete.stats, self._last_progress), error=None)
        if self._stopped.is_set() and complete.status == "completed":
            return CompleteMessage(status="stopped", stats=_stopped_stats(complete.stats, self._last_progress), error=None)
        return complete

    def _run_in_process_worker(self, request: ExportRequest) -> CompleteMessage:
        argv = _build_worker_argv(request)
        args = _build_parser().parse_args(argv)
        output_queue: queue.Queue[str | None] = queue.Queue()
        result: dict[str, int | Exception] = {}
        original_stdout = sys.stdout

        def _cancel_requested() -> bool:
            return self._stopped.is_set() or self._force_stopped.is_set()

        def _target() -> None:
            try:
                args.cancel_requested = _cancel_requested
                sys.stdout = _QueueWriter(output_queue)
                result["exit_code"] = _run_export_worker(args)
            except Exception as exc:
                result["error"] = exc
            finally:
                sys.stdout = original_stdout
                output_queue.put(None)

        thread = threading.Thread(target=_target, daemon=True)
        thread.start()
        return self._collect_in_process_messages(thread, output_queue, result)

    def _collect_in_process_messages(
        self,
        thread: threading.Thread,
        output_queue: queue.Queue[str | None],
        result: dict[str, int | Exception],
    ) -> CompleteMessage:
        reader = _QueueReader(output_queue)
        complete = self._collect_child_messages(_InProcessWorkerProcess(reader))
        thread.join()
        error = result.get("error")
        if isinstance(error, Exception):
            raise error
        exit_code = result.get("exit_code")
        if complete.status == "failed" and isinstance(exit_code, int) and exit_code != 0 and not complete.error:
            return CompleteMessage(status="failed", stats=complete.stats, error=f"Export failed with exit code {exit_code}")
        return complete

    def _spawn_export_process(self, request: ExportRequest) -> subprocess.Popen[str]:
        command = [
            *_worker_entry_command(),
            "--output",
            str(request.output_dir),
            "--state",
            str(request.state_path),
            "--index",
            str(request.index_path),
            "--source",
            request.source_name,
            "--timezone",
            request.timezone_mode,
            "--export-mode",
            request.export_mode,
            "--batch-size",
            str(request.batch_size),
        ]
        if request.input_path is not None:
            command.extend(["--input", str(request.input_path)])
        if request.since_ts is not None:
            command.extend(["--since-ts", str(request.since_ts)])
        if request.until_ts is not None:
            command.extend(["--until-ts", str(request.until_ts)])
        if request.folders:
            command.append("--folders")
            command.extend(request.folders)
        if request.include_subfolders:
            command.append("--include-subfolders")
        else:
            command.append("--no-include-subfolders")
        if request.with_attachments:
            command.append("--with-attachments")
        if request.use_streaming:
            command.append("--streaming")

        popen_kwargs: dict[str, object] = {
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "stdin": subprocess.DEVNULL,
            "text": True,
            "encoding": "utf-8",
            "errors": "replace",
            "bufsize": 1,
        }
        if os.name == "nt":
            popen_kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW

        return subprocess.Popen(command, **popen_kwargs)

    def _collect_child_messages(self, process: subprocess.Popen[str] | _InProcessWorkerProcess) -> CompleteMessage:
        stats: StreamingExportStats | None = None
        error_lines: list[str] = []

        assert process.stdout is not None
        while True:
            line = process.stdout.readline()
            if line == "":
                break
            payload = json.loads(line)
            message_type = payload.get("type")
            if message_type == "progress":
                self._enqueue_progress(payload)
            elif message_type == "complete":
                stats = _stats_from_payload(payload.get("stats"))
                status = str(payload["status"])
                if self._force_stopped.is_set() and status == "stopped":
                    status = "force_stopped"
                return CompleteMessage(status=status, stats=stats, error=payload.get("error"))

        if process.stderr is not None:
            error_lines = [line.rstrip("\n") for line in process.stderr.readlines() if line.strip()]
        returncode = process.wait()
        if self._force_stopped.is_set() and returncode != 0:
            return CompleteMessage(status="force_stopped", stats=_stopped_stats(None, self._last_progress), error=None)
        error = "\n".join(error_lines).strip() or f"Export failed with exit code {returncode}"
        return CompleteMessage(status="failed", stats=stats, error=error)

    def _enqueue_progress(self, payload: dict[str, object]) -> None:
        if self._stopped.is_set() and self._force_stopped.is_set():
            return
        message = ProgressMessage(
            total=int(payload.get("total", 0)),
            processed=int(payload.get("processed", 0)),
            current_subject=str(payload.get("current_subject", "")),
            message=str(payload.get("message", "")),
            determinate=bool(payload.get("determinate", False)),
        )
        self._last_progress = _ProgressSnapshot(total=message.total, processed=message.processed)
        while True:
            try:
                self._progress_queue.put_nowait(message)
                return
            except queue.Full:
                try:
                    self._progress_queue.get_nowait()
                except queue.Empty:
                    logger.warning("Progress queue changed while replacing stale update")
                    continue


class _InProcessWorkerProcess:
    def __init__(self, stdout: TextIO) -> None:
        self.stdout = stdout
        self.stderr: TextIO | None = None

    def wait(self) -> int:
        return 0


def _stopped_stats(
    stats: StreamingExportStats | None,
    last_progress: _ProgressSnapshot,
) -> StreamingExportStats:
    if stats is not None:
        return StreamingExportStats(
            total_mails=stats.total_mails,
            total_exported=stats.total_exported,
            total_skipped=stats.total_skipped,
            total_files_written=stats.total_files_written,
            total_attachments_downloaded=stats.total_attachments_downloaded,
            total_elapsed_seconds=stats.total_elapsed_seconds,
            failed_batches=stats.failed_batches,
            stopped=True,
        )
    return StreamingExportStats(
        total_mails=last_progress.total,
        total_exported=last_progress.processed,
        total_skipped=0,
        total_files_written=0,
        total_attachments_downloaded=0,
        total_elapsed_seconds=0.0,
        failed_batches=(),
        stopped=True,
    )


def _stats_from_payload(payload: object) -> StreamingExportStats | None:
    if not isinstance(payload, dict):
        return None
    return StreamingExportStats(
        total_mails=int(payload.get("total_mails", 0)),
        total_exported=int(payload.get("total_exported", 0)),
        total_skipped=int(payload.get("total_skipped", 0)),
        total_files_written=int(payload.get("total_files_written", 0)),
        total_attachments_downloaded=int(payload.get("total_attachments_downloaded", 0)),
        total_elapsed_seconds=float(payload.get("total_elapsed_seconds", 0.0)),
        failed_batches=tuple(int(item) for item in payload.get("failed_batches", ())),
        stopped=bool(payload.get("stopped", False)),
    )
