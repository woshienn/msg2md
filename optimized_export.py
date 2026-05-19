"""Optimized export implementation for large-scale (10k+) email processing.

This module provides streaming export capabilities to handle very large
mailboxes without excessive memory usage, while reusing all existing logic
from main.py for correctness (staging, rollback, atomic writes, etc.).

Key design decisions:
- COM operations (Outlook) are NOT threaded (COM is not thread-safe).
- We process emails in batches, delegating each batch to main.py's
  well-tested export_all() via FakeMailSource.
- Progress callbacks report progress after each batch for GUI integration.
"""

from __future__ import annotations

import logging
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import List, Protocol, Tuple

from main import CancellationSignal, ExportMode, ExportStats, export_all
from outlook_client import LocalOutlookClient, SavedAttachment
from state_store import StateStore
from subject_grouper import MailLike

logger = logging.getLogger(__name__)


class ExportProgress(Protocol):
    """Protocol for progress reporting callbacks."""

    def __call__(
        self,
        total: int,
        processed: int,
        current_subject: str,
        message: str,
    ) -> None: ...


@dataclass(frozen=True)
class StreamingExportStats:
    """Complete statistics for streaming export."""

    total_mails: int
    total_exported: int
    total_skipped: int
    total_files_written: int
    total_attachments_downloaded: int
    total_elapsed_seconds: float
    failed_batches: Tuple[int, ...]
    stopped: bool = False


class StreamingExporter:
    """Export emails in batches with progress tracking and resumability.

    Each batch is processed by main.py's export_all() to reuse all existing
    logic (staging, rollback, atomic writes, attachment handling).
    """

    def __init__(
        self,
        batch_size: int = 500,
    ):
        self.batch_size = batch_size
        self._stop_event = threading.Event()

    def stop(self) -> None:
        """Signal the exporter to stop after current batch completes."""
        self._stop_event.set()

    def force_stop(self) -> None:
        """Signal the exporter to stop at the earliest safe checkpoint."""
        self._stop_event.set()

    def export_streaming(
        self,
        output_dir: Path,
        state_path: Path,
        index_path: Path,
        source: LocalOutlookClient,
        since_ts: int | None = None,
        until_ts: int | None = None,
        folders: Tuple[str, ...] | None = None,
        timezone_mode: str = "local",
        with_attachments: bool = False,
        export_mode: ExportMode = "incremental",
        include_subfolders: bool = True,
        progress_callback: ExportProgress | None = None,
        cancel_requested: CancellationSignal | None = None,
    ) -> StreamingExportStats:
        """Export emails in streaming batches with progress tracking.

        Process emails in batches to control memory usage and provide
        incremental progress feedback. Each batch is delegated to
        main.py's export_all() for full correctness.
        """
        import time

        store = StateStore(state_path)
        if export_mode != "incremental":
            raise ValueError("streaming export only supports incremental mode")
        output_dir.mkdir(parents=True, exist_ok=True)

        failed_batches: List[int] = []
        stopped = False

        start_time = time.monotonic()
        total_mails = 0
        total_exported = 0
        total_skipped = 0
        total_files_written = 0
        total_attachments_downloaded = 0
        scanned_mails = 0

        for batch_num, batch in enumerate(
            self._iter_batches(
                source,
                store,
                since_ts,
                until_ts,
                folders,
                export_mode,
                include_subfolders,
                progress_callback,
            ),
            start=1,
        ):
            if self._stop_event.is_set() or (cancel_requested is not None and cancel_requested()):
                logger.info("Stop requested, exiting after batch %d", batch_num - 1)
                stopped = True
                break

            batch_total = len(batch)

            if progress_callback is not None:
                progress_callback(
                    0,
                    total_exported + total_skipped,
                    batch[0].subject if batch else "",
                    f"Processing batch {batch_num} ({batch_total} mails)",
                )

            try:
                stats = export_all(
                    output_dir=output_dir,
                    state_path=state_path,
                    index_path=index_path,
                    source=_BatchMailSource(source, batch),
                    since_ts=None,
                    until_ts=None,
                    folders=None,
                    timezone_mode=timezone_mode,
                    with_attachments=with_attachments,
                    export_mode=export_mode,
                    include_subfolders=include_subfolders,
                    progress_callback=None,
                    cancel_requested=cancel_requested,
                )
                total_mails += stats.total
                total_exported += stats.exported
                total_skipped += stats.skipped
                total_files_written += stats.files_written
                total_attachments_downloaded += stats.attachments_downloaded

                if progress_callback is not None:
                    progress_callback(
                        0,
                        total_exported + total_skipped,
                        "",
                        f"Batch {batch_num} complete: {stats.exported} exported, {stats.skipped} skipped",
                    )

            except Exception as e:
                logger.error("Batch %d failed: %s", batch_num, e)
                failed_batches.append(batch_num)

            if self._stop_event.is_set() or (cancel_requested is not None and cancel_requested()):
                stopped = True
                break

        total_elapsed = time.monotonic() - start_time

        return StreamingExportStats(
            total_mails=total_mails,
            total_exported=total_exported,
            total_skipped=total_skipped,
            total_files_written=total_files_written,
            total_attachments_downloaded=total_attachments_downloaded,
            total_elapsed_seconds=total_elapsed,
            failed_batches=tuple(failed_batches),
            stopped=stopped,
        )

    def _iter_batches(
        self,
        source: LocalOutlookClient,
        store: StateStore,
        since_ts: int | None,
        until_ts: int | None,
        folders: Tuple[str, ...] | None,
        export_mode: ExportMode,
        include_subfolders: bool,
        progress_callback: ExportProgress | None = None,
    ) -> Iterator[List[MailLike]]:
        """Iterate through mails in batch-sized chunks."""
        current_batch: List[MailLike] = []
        scanned_mails = 0

        iter_kwargs = {
            "folders": folders,
            "include_subfolders": include_subfolders,
        }
        if isinstance(source, LocalOutlookClient):
            iter_kwargs["newest_first"] = True
            iter_kwargs["since_ts"] = since_ts
            iter_kwargs["until_ts"] = until_ts

        for mail in source.iter_all_mails(**iter_kwargs):
            scanned_mails += 1
            if progress_callback is not None and (scanned_mails == 1 or scanned_mails % 100 == 0):
                progress_callback(0, scanned_mails, mail.subject, f"Scanning Outlook... {scanned_mails} mails scanned")
            if since_ts is not None and not isinstance(source, LocalOutlookClient) and mail.sent_ts < since_ts:
                continue
            if until_ts is not None and not isinstance(source, LocalOutlookClient) and mail.sent_ts > until_ts:
                continue
            if export_mode == "incremental" and store.is_processed(mail.message_id):
                continue

            current_batch.append(mail)

            if len(current_batch) >= self.batch_size:
                if progress_callback is not None:
                    progress_callback(0, scanned_mails, current_batch[0].subject, f"Prepared batch of {len(current_batch)} mails after scanning {scanned_mails}")
                yield current_batch
                current_batch = []

        if current_batch:
            if progress_callback is not None:
                progress_callback(0, scanned_mails, current_batch[0].subject, f"Prepared final batch of {len(current_batch)} mails after scanning {scanned_mails}")
            yield current_batch


class _BatchMailSource:
    """Adapter to expose a batch of mails as a MailSource."""

    def __init__(self, source: LocalOutlookClient, mails: List[MailLike]) -> None:
        self._source = source
        self._mails = mails

    def iter_all_mails(
        self,
        folders: Tuple[str, ...] | None = None,
        newest_first: bool = False,
        include_subfolders: bool = True,
        since_ts: int | None = None,
        until_ts: int | None = None,
    ) -> Iterator[MailLike]:
        return iter(self._mails)

    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[SavedAttachment, ...]:
        return self._source.save_attachments(message_id, output_dir)
