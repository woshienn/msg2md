"""Background worker thread for email export operations.

Runs export in a separate thread to keep the GUI responsive.
Uses a queue for thread-safe communication back to the GUI.
"""

from __future__ import annotations

import logging
import queue
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Tuple

from main import ExportMode, ExportProgress, StopRequested, _build_source, export_all
from optimized_export import StreamingExporter, StreamingExportStats
from outlook_client import FolderSelectorError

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


class ExportWorker(threading.Thread):
    """Background thread that runs email export and reports progress.

    Communicates with the GUI via two queues:
    - progress_queue: yields ProgressMessage updates
    - complete_queue: yields CompleteMessage when done
    """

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
        self._output_dir = output_dir
        self._state_path = state_path
        self._index_path = index_path
        self._source_name = source_name
        self._input_path = input_path
        self._since_ts = since_ts
        self._until_ts = until_ts
        self._folders = folders
        self._include_subfolders = include_subfolders
        self._timezone_mode = timezone_mode
        self._with_attachments = with_attachments
        self._export_mode = export_mode
        self._use_streaming = use_streaming
        self._batch_size = batch_size
        self._progress_queue = progress_queue
        self._complete_queue = complete_queue
        self._exporter = StreamingExporter(batch_size=batch_size)
        self._stopped = threading.Event()
        self._force_stopped = threading.Event()

    def stop(self) -> None:
        """Request the worker to stop after current batch."""
        self._stopped.set()
        self._exporter.stop()

    def force_stop(self) -> None:
        """Request the worker to stop at the earliest safe checkpoint."""
        self._force_stopped.set()
        self._stopped.set()
        self._exporter.force_stop()

    def run(self) -> None:
        """Execute the export operation."""
        stats: StreamingExportStats | None = None
        error: str | None = None
        status = "completed"

        def _cancel_requested() -> bool:
            return self._stopped.is_set()

        def _on_progress(
            total: int,
            processed: int,
            current_subject: str,
            message: str,
        ) -> None:
            if not self._stopped.is_set():
                try:
                    self._progress_queue.put_nowait(
                        ProgressMessage(
                            total=total,
                            processed=processed,
                            current_subject=current_subject,
                            message=message,
                            determinate=total > 0,
                        )
                    )
                except queue.Full:
                    logger.warning("Progress queue full; dropping progress update")

        try:
            source = _build_source(self._source_name, self._input_path)
            if self._use_streaming:
                stats = self._exporter.export_streaming(
                    output_dir=self._output_dir,
                    state_path=self._state_path,
                    index_path=self._index_path,
                    source=source,
                    since_ts=self._since_ts,
                    until_ts=self._until_ts,
                    folders=self._folders,
                    timezone_mode=self._timezone_mode,
                    with_attachments=self._with_attachments,
                    export_mode=self._export_mode,
                    include_subfolders=self._include_subfolders,
                    progress_callback=_on_progress,
                    cancel_requested=_cancel_requested,
                )
                if stats.stopped:
                    status = "force_stopped" if self._force_stopped.is_set() else "stopped"
            else:
                result = export_all(
                    output_dir=self._output_dir,
                    state_path=self._state_path,
                    index_path=self._index_path,
                    source=source,
                    since_ts=self._since_ts,
                    until_ts=self._until_ts,
                    folders=self._folders,
                    timezone_mode=self._timezone_mode,
                    with_attachments=self._with_attachments,
                    export_mode=self._export_mode,
                    include_subfolders=self._include_subfolders,
                    progress_callback=_on_progress,
                    cancel_requested=_cancel_requested,
                )
                if self._force_stopped.is_set():
                    status = "force_stopped"
                elif self._stopped.is_set():
                    status = "stopped"
                stats = StreamingExportStats(
                    total_mails=result.total,
                    total_exported=result.exported,
                    total_skipped=result.skipped,
                    total_files_written=result.files_written,
                    total_attachments_downloaded=result.attachments_downloaded,
                    total_elapsed_seconds=0.0,
                    failed_batches=(),
                    stopped=status != "completed",
                )
        except StopRequested:
            status = "force_stopped" if self._force_stopped.is_set() else "stopped"
            stats = StreamingExportStats(
                total_mails=0,
                total_exported=0,
                total_skipped=0,
                total_files_written=0,
                total_attachments_downloaded=0,
                total_elapsed_seconds=0.0,
                failed_batches=(),
                stopped=True,
            )
        except FolderSelectorError as exc:
            status = "failed"
            error = f"Folder error: {exc}"
        except RuntimeError as exc:
            status = "failed"
            error = f"Outlook error: {exc}"
        except Exception as exc:
            status = "failed"
            logger.exception("Export failed")
            error = f"Export failed: {exc}\n{traceback.format_exc()}"

        try:
            self._complete_queue.put_nowait(
                CompleteMessage(status=status, stats=stats, error=error)
            )
        except queue.Full:
            pass
