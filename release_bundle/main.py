from __future__ import annotations

import argparse
import hashlib
import logging
import os
import re
import subprocess
import tempfile
import json
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Dict, Iterable, Iterator, Literal, Protocol, Tuple

from attachment_fetcher import FetchStats, fetch_attachments
from attachment_indexer import AttachmentIndex
from markdown_renderer import AttachmentLink, GroupedMail, render_group_markdown, _split_embedded_mail_segments
from offline_sources import MsgFileSource, PstFileSource
from outlook_client import FolderSelectorError, LocalOutlookClient, SavedAttachment
from state_store import StateStore
from subject_grouper import AttachmentMeta, MailLike, group_key, normalize_subject


logger = logging.getLogger(__name__)


class MailSource(Protocol):
    def iter_all_mails(
        self,
        folders: Tuple[str, ...] | None = None,
        newest_first: bool = False,
        include_subfolders: bool = True,
        since_ts: int | None = None,
        until_ts: int | None = None,
    ) -> Iterator[MailLike]: ...


class AttachmentSource(Protocol):
    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[Path | SavedAttachment, ...]: ...


ExportMode = Literal["incremental", "overwrite"]


@dataclass(frozen=True)
class ExportStats:
    total: int
    exported: int
    skipped: int
    files_written: int
    attachments_downloaded: int = 0


@dataclass(frozen=True)
class _StagedAttachment:
    final_path: Path
    staged_path: Path
    link: AttachmentLink
    backup_path: Path | None = None


@dataclass(frozen=True)
class FakeMailSource:
    mails: Tuple[MailLike, ...]

    def iter_all_mails(
        self,
        folders: Tuple[str, ...] | None = None,
        newest_first: bool = False,
        include_subfolders: bool = True,
        since_ts: int | None = None,
        until_ts: int | None = None,
    ) -> Iterator[MailLike]:
        return iter(self.mails)


MAX_FILENAME_LEN = 120


def _safe_attachment_filename(name: str) -> str:
    invalid = '<>:"/\\|?*\n\r\t'
    base_name = Path(name).name.strip()
    sanitized = "".join("_" if ch in invalid else ch for ch in base_name)
    compact = " ".join(sanitized.split()) or "attachment.bin"

    if len(compact) <= MAX_FILENAME_LEN:
        return compact

    original = Path(compact)
    suffix = original.suffix[:20]
    stem = original.stem or "attachment"
    digest = hashlib.sha1(compact.encode("utf-8")).hexdigest()[:10]
    keep = max(1, MAX_FILENAME_LEN - len(suffix) - 11)
    return f"{stem[:keep]}_{digest}{suffix}"


def _attachment_export_name(message_id: str, original_name: str) -> str:
    base = _safe_attachment_filename(original_name)
    original = Path(base)
    stem = original.stem or "attachment"
    suffix = original.suffix
    digest = hashlib.sha1(message_id.encode("utf-8")).hexdigest()[:8]
    max_stem_len = max(1, MAX_FILENAME_LEN - len(suffix) - len(digest) - 1)
    return f"{stem[:max_stem_len]}_{digest}{suffix}"


def _safe_filename(name: str) -> str:
    invalid = '<>:"/\\|?*\n\r\t'
    sanitized = "".join("_" if ch in invalid else ch for ch in name).strip()
    compact = " ".join(sanitized.split())
    base = compact or "(no subject)"

    if len(base) <= MAX_FILENAME_LEN:
        return base

    digest = hashlib.sha1(base.encode("utf-8")).hexdigest()[:10]
    keep = max(1, MAX_FILENAME_LEN - 11)
    return f"{base[:keep]}_{digest}"


def _tzinfo_for_mode(mode: str):
    if mode == "utc":
        return timezone.utc
    return datetime.now().astimezone().tzinfo or timezone.utc


def _parse_date_to_ts(value: str, *, end_of_day: bool = False, timezone_mode: str = "local") -> int:
    parsed = datetime.strptime(value, "%Y-%m-%d")
    if end_of_day:
        parsed = parsed.replace(hour=23, minute=59, second=59)
    tz = _tzinfo_for_mode(timezone_mode)
    return int(parsed.replace(tzinfo=tz).timestamp())


def _day_folder_name(ts: int, *, timezone_mode: str) -> str:
    tz = _tzinfo_for_mode(timezone_mode)
    return datetime.fromtimestamp(ts, tz=tz).strftime("%Y-%m-%d")


def _rendered_mail_range(mails: Tuple[MailLike, ...], *, timezone_mode: str) -> Tuple[MailLike, ...]:
    sorted_mails = tuple(sorted(mails, key=lambda m: m.sent_ts))
    if len(sorted_mails) != 1:
        return sorted_mails
    return tuple(sorted(_split_embedded_mail_segments(sorted_mails[0], timezone_mode=timezone_mode), key=lambda m: m.sent_ts))


def _date_range_md_filename(mails: Tuple[MailLike, ...], *, timezone_mode: str) -> str:
    tz = _tzinfo_for_mode(timezone_mode)
    start_ts = min(mail.sent_ts for mail in mails)
    end_ts = max(mail.sent_ts for mail in mails)
    start = datetime.fromtimestamp(start_ts, tz=tz).strftime("%Y.%m.%d")
    end = datetime.fromtimestamp(end_ts, tz=tz).strftime("%Y.%m.%d")
    return f"{start}-{end}.md"


def _existing_export_markdown_files(subject_dir: Path, current_filename: str) -> tuple[Path, ...]:
    export_name_re = re.compile(r"^\d{4}\.\d{2}\.\d{2}-\d{4}\.\d{2}\.\d{2}\.md$")
    return tuple(
        path
        for path in subject_dir.iterdir()
        if path.is_file() and export_name_re.fullmatch(path.name) and path.name != current_filename
    )


def _write_text_atomically(file_path: Path, content: str) -> None:
    file_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(dir=file_path.parent, prefix=f".{file_path.name}.", suffix=".tmp")
    temp_path = Path(temp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(content)
        temp_path.replace(file_path)
    except Exception:
        try:
            temp_path.unlink(missing_ok=True)
        finally:
            raise


def _unlink_if_exists(path: Path) -> None:
    path.unlink(missing_ok=True)


def _validate_saved_attachment_path(path: Path, staging_dir: Path) -> Path:
    resolved = path.resolve()
    try:
        resolved.relative_to(staging_dir.resolve())
    except ValueError as exc:
        raise ValueError("Attachment source returned path outside staging directory") from exc
    return resolved


def _backup_path_for(final_path: Path) -> Path:
    return final_path.parent / f".{final_path.name}.bak"


def _commit_staged_attachments(staged_files: tuple[_StagedAttachment, ...]) -> tuple[_StagedAttachment, ...]:
    committed: list[_StagedAttachment] = []
    try:
        for staged in staged_files:
            backup_path = _backup_path_for(staged.final_path)
            _unlink_if_exists(backup_path)
            current = _StagedAttachment(
                final_path=staged.final_path,
                staged_path=staged.staged_path,
                link=staged.link,
                backup_path=None,
            )
            if staged.final_path.exists():
                staged.final_path.replace(backup_path)
                current = _StagedAttachment(
                    final_path=staged.final_path,
                    staged_path=staged.staged_path,
                    link=staged.link,
                    backup_path=backup_path,
                )
            committed.append(current)
            staged.staged_path.replace(staged.final_path)
        return tuple(committed)
    except Exception:
        for staged in reversed(committed):
            _unlink_if_exists(staged.final_path)
            if staged.backup_path is not None and staged.backup_path.exists():
                staged.backup_path.replace(staged.final_path)
        raise


def _finalize_staged_attachments(staged_files: tuple[_StagedAttachment, ...]) -> None:
    for staged in staged_files:
        if staged.backup_path is not None:
            _unlink_if_exists(staged.backup_path)


def _rollback_staged_attachments(staged_files: tuple[_StagedAttachment, ...]) -> None:
    for staged in staged_files:
        _unlink_if_exists(staged.final_path)
        if staged.backup_path is not None and staged.backup_path.exists():
            staged.backup_path.replace(staged.final_path)


def _normalize_attachment_match_key(
    filename: str | None,
    content_id: str | None,
    content_location: str | None,
) -> tuple[str, str, str]:
    normalized_name = _safe_attachment_filename(filename or "").lower() if filename else ""
    normalized_content_id = (content_id or "").strip().lower()
    normalized_content_location = (content_location or "").strip().lower()
    return normalized_name, normalized_content_id, normalized_content_location


def _saved_attachment_match_candidates(saved_attachment: SavedAttachment) -> tuple[tuple[str, str, str], ...]:
    primary = _normalize_attachment_match_key(
        saved_attachment.filename,
        saved_attachment.content_id,
        saved_attachment.content_location,
    )
    candidates = [primary]
    saved_path_name = _safe_attachment_filename(saved_attachment.path.name).lower()
    if saved_path_name and saved_path_name != primary[0]:
        candidates.append(
            _normalize_attachment_match_key(
                saved_path_name,
                saved_attachment.content_id,
                saved_attachment.content_location,
            )
        )
    return tuple(candidates)


def _match_attachment_meta(
    attachment_metas: Tuple[AttachmentMeta, ...],
    saved_attachment: SavedAttachment,
    used_indexes: set[int],
) -> AttachmentMeta | None:
    target_keys = _saved_attachment_match_candidates(saved_attachment)
    for index, attachment_meta in enumerate(attachment_metas):
        if index in used_indexes:
            continue
        candidate_key = _normalize_attachment_match_key(
            attachment_meta.filename,
            attachment_meta.content_id,
            attachment_meta.content_location,
        )
        if candidate_key in target_keys:
            used_indexes.add(index)
            return attachment_meta

    for index, attachment_meta in enumerate(attachment_metas):
        if index in used_indexes:
            continue
        if attachment_meta.content_id and saved_attachment.content_id and attachment_meta.content_id == saved_attachment.content_id:
            used_indexes.add(index)
            return attachment_meta
        if attachment_meta.content_location and saved_attachment.content_location and attachment_meta.content_location == saved_attachment.content_location:
            used_indexes.add(index)
            return attachment_meta

    for index, attachment_meta in enumerate(attachment_metas):
        if index in used_indexes:
            continue
        if attachment_meta.filename and any(attachment_meta.filename.lower() == target_key[0] for target_key in target_keys if target_key[0]):
            used_indexes.add(index)
            return attachment_meta

    return None


def _stage_attachment_links(
    mails: tuple[MailLike, ...],
    *,
    attachment_source: AttachmentSource,
    subject_dir: Path,
    staging_dir: Path,
) -> tuple[dict[str, tuple[AttachmentLink, ...]], tuple[_StagedAttachment, ...], int]:
    attachment_links: dict[str, tuple[AttachmentLink, ...]] = {}
    staged_files: list[_StagedAttachment] = []
    downloaded = 0

    for mail in mails:
        saved = attachment_source.save_attachments(mail.message_id, staging_dir)
        downloaded += len(saved)
        if not saved:
            continue

        links: list[AttachmentLink] = []
        used_attachment_meta_indexes: set[int] = set()
        for index, saved_attachment in enumerate(saved):
            matched_attachment_meta = None
            used_fallback_index = False
            if isinstance(saved_attachment, SavedAttachment):
                matched_attachment_meta = _match_attachment_meta(
                    mail.attachments,
                    saved_attachment,
                    used_attachment_meta_indexes,
                )
            attachment_meta = matched_attachment_meta
            if attachment_meta is None and not isinstance(saved_attachment, SavedAttachment) and index < len(mail.attachments):
                attachment_meta = mail.attachments[index]
                used_attachment_meta_indexes.add(index)
                used_fallback_index = True
            source_path = saved_attachment.path if isinstance(saved_attachment, SavedAttachment) else saved_attachment
            source_path = source_path if source_path.is_absolute() else staging_dir / source_path
            source_resolved = _validate_saved_attachment_path(source_path, staging_dir)
            target_name = _attachment_export_name(mail.message_id, source_resolved.name)
            final_path = subject_dir / target_name
            staged_path = staging_dir / target_name
            if source_resolved != staged_path:
                _unlink_if_exists(staged_path)
                source_resolved.replace(staged_path)
            content_id = saved_attachment.content_id if isinstance(saved_attachment, SavedAttachment) else None
            content_location = saved_attachment.content_location if isinstance(saved_attachment, SavedAttachment) else None
            is_inline = saved_attachment.is_inline if isinstance(saved_attachment, SavedAttachment) else False
            link = AttachmentLink(
                path=target_name,
                display_name=(
                    attachment_meta.filename
                    if attachment_meta is not None and not used_fallback_index
                    else source_resolved.name
                ),
                content_id=content_id,
                content_location=content_location,
                is_inline=is_inline,
            )
            links.append(link)
            staged_files.append(
                _StagedAttachment(
                    final_path=final_path,
                    staged_path=staged_path,
                    link=link,
                )
            )
        attachment_links[mail.message_id] = tuple(links)

    return attachment_links, tuple(staged_files), downloaded


class ExportProgress(Protocol):
    def __call__(self, total: int, processed: int, current_subject: str, message: str) -> None: ...


class CancellationSignal(Protocol):
    def __call__(self) -> bool: ...


class StopRequested(Exception):
    pass


def _notify_progress(
    progress_callback: ExportProgress | None,
    total: int,
    processed: int,
    current_subject: str,
    message: str,
) -> None:
    if progress_callback is None:
        return
    try:
        progress_callback(total, processed, current_subject, message)
    except Exception:
        logger.exception("Progress callback failed")


def _is_cancelled(cancel_requested: CancellationSignal | None) -> bool:
    if cancel_requested is None:
        return False
    try:
        return cancel_requested()
    except Exception:
        logger.exception("Cancellation callback failed")
        return False


def _raise_if_cancelled(cancel_requested: CancellationSignal | None) -> None:
    if _is_cancelled(cancel_requested):
        raise StopRequested


def _iter_all_mails_compat(
    source: MailSource,
    folders: Tuple[str, ...] | None,
    include_subfolders: bool,
    newest_first: bool = False,
    since_ts: int | None = None,
    until_ts: int | None = None,
) -> Iterator[MailLike]:
    try:
        return source.iter_all_mails(
            folders=folders,
            newest_first=newest_first,
            include_subfolders=include_subfolders,
            since_ts=since_ts,
            until_ts=until_ts,
        )
    except TypeError as exc:
        message = str(exc)
        if "since_ts" not in message and "until_ts" not in message:
            if "newest_first" not in message and "include_subfolders" not in message:
                raise
        try:
            return source.iter_all_mails(
                folders=folders,
                newest_first=newest_first,
                include_subfolders=include_subfolders,
            )
        except TypeError as nested_exc:
            if "newest_first" not in str(nested_exc) and "include_subfolders" not in str(nested_exc):
                raise
            try:
                return source.iter_all_mails(
                    folders=folders,
                    include_subfolders=include_subfolders,
                )
            except TypeError as legacy_exc:
                if "include_subfolders" not in str(legacy_exc):
                    raise
                return source.iter_all_mails(folders=folders)


def export_all(
    output_dir: Path,
    state_path: Path,
    index_path: Path,
    source: MailSource,
    since_ts: int | None = None,
    until_ts: int | None = None,
    folders: Tuple[str, ...] | None = None,
    timezone_mode: str = "local",
    with_attachments: bool = False,
    export_mode: ExportMode = "incremental",
    include_subfolders: bool = True,
    progress_callback: ExportProgress | None = None,
    cancel_requested: CancellationSignal | None = None,
) -> ExportStats:
    if export_mode not in ("incremental", "overwrite"):
        raise ValueError("export_mode must be incremental or overwrite")

    store = StateStore(state_path)
    index = AttachmentIndex(index_path)
    group_state: Dict[str, Dict[str, object]] = {}
    grouped: Dict[str, list[MailLike]] = {}

    total = 0
    exported = 0
    skipped = 0
    pending_index_rows: list[tuple[str, str, str]] = []
    seen_message_ids: set[str] = set()

    for mail in _iter_all_mails_compat(
        source,
        folders,
        include_subfolders,
        newest_first=isinstance(source, LocalOutlookClient),
        since_ts=since_ts,
        until_ts=until_ts,
    ):
        _raise_if_cancelled(cancel_requested)
        total += 1

        if since_ts is not None and mail.sent_ts < since_ts:
            skipped += 1
            continue

        if until_ts is not None and mail.sent_ts > until_ts:
            skipped += 1
            continue

        if export_mode == "incremental" and store.is_processed(mail.message_id):
            skipped += 1
            continue

        if mail.message_id in seen_message_ids:
            skipped += 1
            continue

        seen_message_ids.add(mail.message_id)

        key = group_key(mail, group_state)
        grouped.setdefault(key, []).append(mail)
        pending_index_rows.append((mail.message_id, key, normalize_subject(mail.subject)))
        exported += 1

    output_dir.mkdir(parents=True, exist_ok=True)
    files_written = 0
    attachments_downloaded = 0
    attachment_source = source if with_attachments and hasattr(source, "save_attachments") else None

    total_groups = len(grouped)
    try:
        for group_index, (key, mails) in enumerate(grouped.items(), start=1):
            _raise_if_cancelled(cancel_requested)
            sorted_mails = tuple(sorted(mails, key=lambda m: m.sent_ts))
            subject = normalize_subject(sorted_mails[0].subject)
            subject_dir = output_dir / _safe_filename(key)
            subject_dir.mkdir(parents=True, exist_ok=True)

            attachment_links: Dict[str, Tuple[AttachmentLink, ...]] = {}
            staged_attachments: tuple[_StagedAttachment, ...] = ()
            rendered_mails = _rendered_mail_range(sorted_mails, timezone_mode=timezone_mode)
            export_filename = _date_range_md_filename(rendered_mails, timezone_mode=timezone_mode)

            _notify_progress(
                progress_callback,
                total_groups,
                group_index - 1,
                subject,
                f"Processing {subject} ({group_index}/{total_groups})",
            )

            if with_attachments and attachment_source is not None:
                with tempfile.TemporaryDirectory(dir=subject_dir, prefix=".attachments_tmp_") as staging_root:
                    staging_dir = Path(staging_root)
                    attachment_links, prepared_attachments, downloaded = _stage_attachment_links(
                        sorted_mails,
                        attachment_source=attachment_source,
                        subject_dir=subject_dir,
                        staging_dir=staging_dir,
                    )
                    attachments_downloaded += downloaded

                    payload = GroupedMail(group_key=key, subject=subject, mails=sorted_mails)
                    content = render_group_markdown(
                        payload,
                        timezone_mode=timezone_mode,
                        attachment_links_by_message_id=attachment_links,
                    )
                    file_path = subject_dir / export_filename
                    committed_attachments = _commit_staged_attachments(prepared_attachments)
                    try:
                        _write_text_atomically(file_path, content)
                    except Exception:
                        _rollback_staged_attachments(committed_attachments)
                        raise
                    _finalize_staged_attachments(committed_attachments)
            else:
                payload = GroupedMail(group_key=key, subject=subject, mails=sorted_mails)
                content = render_group_markdown(
                    payload,
                    timezone_mode=timezone_mode,
                    attachment_links_by_message_id=attachment_links,
                )
                file_path = subject_dir / export_filename
                _write_text_atomically(file_path, content)

            for old_md in _existing_export_markdown_files(subject_dir, export_filename):
                old_md.unlink()
            files_written += 1
    except StopRequested:
        _notify_progress(
            progress_callback,
            total_groups,
            min(files_written, total_groups),
            "",
            f"Export stopped: {exported} mails, {files_written} files",
        )
        return ExportStats(
            total=total,
            exported=exported,
            skipped=skipped,
            files_written=files_written,
            attachments_downloaded=attachments_downloaded,
        )

    store.mark_processed_many(
        ((message_id, key) for message_id, key, _ in pending_index_rows),
        replace=export_mode == "overwrite",
    )
    index.add_messages(pending_index_rows, replace=export_mode == "overwrite")

    _notify_progress(
        progress_callback,
        total_groups,
        total_groups,
        "",
        f"Export complete: {exported} mails, {files_written} files",
    )

    return ExportStats(
        total=total,
        exported=exported,
        skipped=skipped,
        files_written=files_written,
        attachments_downloaded=attachments_downloaded,
    )


def _build_source(source_name: str, input_path: Path | None):
    if source_name == "outlook":
        return LocalOutlookClient()
    if source_name == "msg":
        if input_path is None:
            raise ValueError("--input is required when --source=msg")
        return MsgFileSource(input_path)
    if source_name == "pst":
        if input_path is None:
            raise ValueError("--input is required when --source=pst")
        return PstFileSource(input_path)
    raise ValueError(f"unsupported source: {source_name}")


def _ensure_windows() -> None:
    if os.name != "nt":
        raise ValueError("This command is only supported on Windows")


def _windows_startup_folder() -> Path:
    appdata = os.environ.get("APPDATA")
    if not appdata:
        raise ValueError("APPDATA is not set")
    return Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"


def _windows_write_startup_cmd(*, app_name: str, exe_path: Path, args: str = "") -> Path:
    startup_dir = _windows_startup_folder()
    startup_dir.mkdir(parents=True, exist_ok=True)
    script_path = startup_dir / f"{app_name}.cmd"
    quoted_exe = f'"{str(exe_path)}"'
    command_line = f"{quoted_exe} {args}".strip()
    script_content = f"@echo off\r\nstart \"\" {command_line}\r\n"
    _write_text_atomically(script_path, script_content)
    return script_path


def _windows_task_script_dir() -> Path:
    local_appdata = os.environ.get("LOCALAPPDATA")
    if not local_appdata:
        raise ValueError("LOCALAPPDATA is not set")
    return Path(local_appdata) / "msg2md"


def _windows_write_task_cmd(*, task_name: str, exe_path: Path, args: str = "") -> Path:
    script_dir = _windows_task_script_dir()
    script_dir.mkdir(parents=True, exist_ok=True)
    script_path = script_dir / f"{task_name}.cmd"
    quoted_exe = f'"{str(exe_path)}"'
    command_line = f"{quoted_exe} {args}".strip()
    script_content = f"@echo off\r\nstart \"\" {command_line}\r\n"
    _write_text_atomically(script_path, script_content)
    return script_path


def _windows_delete_task_cmd(*, task_name: str) -> None:
    script_path = _windows_task_script_dir() / f"{task_name}.cmd"
    script_path.unlink(missing_ok=True)


def _windows_delete_startup_cmd(*, app_name: str) -> None:
    script_path = _windows_startup_folder() / f"{app_name}.cmd"
    script_path.unlink(missing_ok=True)


def _run_schtasks(arguments: tuple[str, ...]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        ["schtasks", *arguments],
        check=False,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def _windows_upsert_daily_task(*, task_name: str, exe_path: Path, start_time: str, args: str = "") -> None:
    script_path = _windows_write_task_cmd(task_name=task_name, exe_path=exe_path, args=args)
    result = _run_schtasks(
        (
            "/Create",
            "/F",
            "/SC",
            "DAILY",
            "/TN",
            task_name,
            "/TR",
            str(script_path),
            "/ST",
            start_time,
        )
    )
    if result.returncode != 0:
        message = (result.stderr or result.stdout).strip() or "unknown schtasks error"
        raise ValueError(f"Failed to create scheduled task: {message}")


def _windows_delete_task(*, task_name: str) -> None:
    result = _run_schtasks(("/Delete", "/F", "/TN", task_name))
    if result.returncode != 0 and "cannot find" not in (result.stderr or "").lower():
        message = (result.stderr or result.stdout).strip() or "unknown schtasks error"
        raise ValueError(f"Failed to delete scheduled task: {message}")
    _windows_delete_task_cmd(task_name=task_name)


def fetch_attachments_on_demand(
    output_dir: Path,
    index_path: Path,
    source: AttachmentSource,
    by: str,
    value: str,
) -> FetchStats:
    index = AttachmentIndex(index_path)
    return fetch_attachments(
        source=source,
        index=index,
        output_dir=output_dir,
        by=by,
        value=value,
    )


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Export Outlook mail to Markdown")
    sub = parser.add_subparsers(dest="command", required=True)

    export_parser = sub.add_parser("export", help="Export all mails")
    export_parser.add_argument("--output", required=True, type=Path)
    export_parser.add_argument("--state", required=True, type=Path)
    export_parser.add_argument("--index", required=True, type=Path)
    export_parser.add_argument(
        "--since",
        required=False,
        help="Start date YYYY-MM-DD (00:00:00 in selected timezone, inclusive)",
    )
    export_parser.add_argument(
        "--until",
        required=False,
        help="End date YYYY-MM-DD (23:59:59 in selected timezone, inclusive)",
    )
    export_parser.add_argument("--folders", nargs="+", required=False, help="Only export selected Outlook folders (name or path)")
    export_parser.add_argument(
        "--include-subfolders",
        dest="include_subfolders",
        action="store_true",
        default=True,
        help="Include child folders when Outlook folder filters are used (default)",
    )
    export_parser.add_argument(
        "--no-include-subfolders",
        dest="include_subfolders",
        action="store_false",
        help="Match only the exact selected Outlook folders",
    )
    export_parser.add_argument("--source", choices=("outlook", "msg", "pst"), default="outlook")
    export_parser.add_argument("--input", required=False, type=Path, help="Input file or directory for msg/pst sources")
    export_parser.add_argument("--timezone", choices=("local", "utc"), default="local")
    export_parser.add_argument("--with-attachments", action="store_true", help="Download attachments during export")
    export_parser.add_argument(
        "--export-mode",
        choices=("incremental", "overwrite"),
        default="incremental",
        help="Export mode: incremental skips processed messages; overwrite regenerates matching exports",
    )
    export_parser.add_argument("--streaming", action="store_true", help="Use streaming export batches (Outlook source)")
    export_parser.add_argument("--batch-size", type=int, default=50, help="Streaming batch size")

    worker_parser = sub.add_parser("export-worker", help="Run export as a supervised worker process")
    worker_parser.add_argument("--output", required=True, type=Path)
    worker_parser.add_argument("--state", required=True, type=Path)
    worker_parser.add_argument("--index", required=True, type=Path)
    worker_parser.add_argument("--source", choices=("outlook", "msg", "pst"), default="outlook")
    worker_parser.add_argument("--input", required=False, type=Path, help="Input file or directory for msg/pst sources")
    worker_parser.add_argument("--since-ts", required=False, type=int)
    worker_parser.add_argument("--until-ts", required=False, type=int)
    worker_parser.add_argument("--folders", nargs="+", required=False, help="Only export selected Outlook folders (name or path)")
    worker_parser.add_argument(
        "--include-subfolders",
        dest="include_subfolders",
        action="store_true",
        default=True,
    )
    worker_parser.add_argument(
        "--no-include-subfolders",
        dest="include_subfolders",
        action="store_false",
    )
    worker_parser.add_argument("--timezone", choices=("local", "utc"), default="local")
    worker_parser.add_argument("--with-attachments", action="store_true")
    worker_parser.add_argument(
        "--export-mode",
        choices=("incremental", "overwrite"),
        default="incremental",
    )
    worker_parser.add_argument("--streaming", action="store_true")
    worker_parser.add_argument("--batch-size", type=int, default=50)

    fetch_parser = sub.add_parser("fetch-attachments", help="Download attachments on demand")
    fetch_parser.add_argument("--output", required=True, type=Path)
    fetch_parser.add_argument("--index", required=True, type=Path)
    fetch_parser.add_argument("--by", required=True, choices=("message-id", "subject-file"))
    fetch_parser.add_argument("--value", required=True)
    fetch_parser.add_argument("--source", choices=("outlook", "msg", "pst"), default="outlook")
    fetch_parser.add_argument("--input", required=False, type=Path, help="Input file or directory for msg/pst sources")

    startup_parser = sub.add_parser("startup", help="Configure Windows startup entry")
    startup_sub = startup_parser.add_subparsers(dest="startup_command", required=True)

    startup_enable = startup_sub.add_parser("enable", help="Enable app auto-start on Windows login")
    startup_enable.add_argument("--app-name", required=False, default="msg2md")
    startup_enable.add_argument("--exe", required=True, type=Path, help="Path to msg2md exe")
    startup_enable.add_argument("--args", required=False, default="", help="Arguments passed to exe")

    startup_disable = startup_sub.add_parser("disable", help="Disable app auto-start on Windows login")
    startup_disable.add_argument("--app-name", required=False, default="msg2md")

    schedule_parser = sub.add_parser("schedule", help="Configure Windows scheduled run")
    schedule_sub = schedule_parser.add_subparsers(dest="schedule_command", required=True)

    schedule_enable = schedule_sub.add_parser("enable", help="Create/update daily scheduled task")
    schedule_enable.add_argument("--task-name", required=False, default="msg2md-daily")
    schedule_enable.add_argument("--exe", required=True, type=Path, help="Path to msg2md exe")
    schedule_enable.add_argument("--time", required=True, help="Daily start time in HH:MM (24h)")
    schedule_enable.add_argument("--args", required=False, default="", help="Arguments passed to exe")

    schedule_disable = schedule_sub.add_parser("disable", help="Delete scheduled task")
    schedule_disable.add_argument("--task-name", required=False, default="msg2md-daily")

    return parser


def _emit_worker_message(payload: dict[str, object]) -> None:
    print(json.dumps(payload, ensure_ascii=False), flush=True)


def _run_export_worker(args: argparse.Namespace) -> int:
    try:
        source = _build_source(args.source, args.input)
    except ValueError as exc:
        _emit_worker_message({"type": "complete", "status": "failed", "stats": None, "error": str(exc)})
        return 1

    def _on_progress(total: int, processed: int, current_subject: str, message: str) -> None:
        _emit_worker_message(
            {
                "type": "progress",
                "total": total,
                "processed": processed,
                "current_subject": current_subject,
                "message": message,
                "determinate": total > 0,
            }
        )

    try:
        folders = tuple(args.folders) if args.folders else None
        if args.streaming:
            if args.batch_size <= 0:
                raise ValueError("--batch-size must be greater than 0")
            from optimized_export import StreamingExporter

            exporter = StreamingExporter(batch_size=args.batch_size)
            stats = exporter.export_streaming(
                output_dir=args.output,
                state_path=args.state,
                index_path=args.index,
                source=source,
                since_ts=args.since_ts,
                until_ts=args.until_ts,
                folders=folders,
                timezone_mode=args.timezone,
                with_attachments=args.with_attachments,
                export_mode=args.export_mode,
                include_subfolders=args.include_subfolders,
                progress_callback=_on_progress,
            )
            _emit_worker_message(
                {
                    "type": "complete",
                    "status": "stopped" if stats.stopped else "completed",
                    "stats": {
                        "total_mails": stats.total_mails,
                        "total_exported": stats.total_exported,
                        "total_skipped": stats.total_skipped,
                        "total_files_written": stats.total_files_written,
                        "total_attachments_downloaded": stats.total_attachments_downloaded,
                        "total_elapsed_seconds": stats.total_elapsed_seconds,
                        "failed_batches": list(stats.failed_batches),
                        "stopped": stats.stopped,
                    },
                    "error": None,
                }
            )
            return 0

        result = export_all(
            output_dir=args.output,
            state_path=args.state,
            index_path=args.index,
            source=source,
            since_ts=args.since_ts,
            until_ts=args.until_ts,
            folders=folders,
            timezone_mode=args.timezone,
            with_attachments=args.with_attachments,
            export_mode=args.export_mode,
            include_subfolders=args.include_subfolders,
            progress_callback=_on_progress,
        )
        _emit_worker_message(
            {
                "type": "complete",
                "status": "completed",
                "stats": {
                    "total_mails": result.total,
                    "total_exported": result.exported,
                    "total_skipped": result.skipped,
                    "total_files_written": result.files_written,
                    "total_attachments_downloaded": result.attachments_downloaded,
                    "total_elapsed_seconds": 0.0,
                    "failed_batches": [],
                    "stopped": False,
                },
                "error": None,
            }
        )
        return 0
    except Exception as exc:
        _emit_worker_message({"type": "complete", "status": "failed", "stats": None, "error": str(exc)})
        return 1


def main(argv: Iterable[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if args.command == "export-worker":
        return _run_export_worker(args)

    if args.command == "export":
        try:
            since_ts = _parse_date_to_ts(args.since, timezone_mode=args.timezone) if args.since else None
            until_ts = _parse_date_to_ts(args.until, end_of_day=True, timezone_mode=args.timezone) if args.until else None
            source = _build_source(args.source, args.input)
        except ValueError as exc:
            parser.error(str(exc))

        if since_ts is not None and until_ts is not None and since_ts > until_ts:
            parser.error("--since must be less than or equal to --until")
        folders = tuple(args.folders) if args.folders else None
        try:
            if args.streaming:
                if args.batch_size <= 0:
                    parser.error("--batch-size must be greater than 0")
                from optimized_export import StreamingExporter

                exporter = StreamingExporter(batch_size=args.batch_size)
                stats = exporter.export_streaming(
                    output_dir=args.output,
                    state_path=args.state,
                    index_path=args.index,
                    source=source,
                    since_ts=since_ts,
                    until_ts=until_ts,
                    folders=folders,
                    timezone_mode=args.timezone,
                    with_attachments=args.with_attachments,
                    export_mode=args.export_mode,
                    include_subfolders=args.include_subfolders,
                )
                print(
                    f"total={stats.total_mails} exported={stats.total_exported} skipped={stats.total_skipped} files={stats.total_files_written} attachments={stats.total_attachments_downloaded}"
                )
                return 0
            stats = export_all(
                output_dir=args.output,
                state_path=args.state,
                index_path=args.index,
                source=source,
                since_ts=since_ts,
                until_ts=until_ts,
                folders=folders,
                timezone_mode=args.timezone,
                with_attachments=args.with_attachments,
                export_mode=args.export_mode,
                include_subfolders=args.include_subfolders,
            )
        except FolderSelectorError as exc:
            parser.error(str(exc))
        print(
            f"total={stats.total} exported={stats.exported} skipped={stats.skipped} files={stats.files_written} attachments={stats.attachments_downloaded}"
        )
        return 0

    if args.command == "fetch-attachments":
        try:
            source = _build_source(args.source, args.input)
        except ValueError as exc:
            parser.error(str(exc))
        stats = fetch_attachments_on_demand(
            output_dir=args.output,
            index_path=args.index,
            source=source,
            by=args.by,
            value=args.value,
        )
        print(f"requested={stats.requested} downloaded={stats.downloaded}")
        return 0

    if args.command == "startup":
        try:
            _ensure_windows()
            if args.startup_command == "enable":
                script_path = _windows_write_startup_cmd(app_name=args.app_name, exe_path=args.exe, args=args.args)
                print(f"startup_enabled={script_path}")
                return 0
            if args.startup_command == "disable":
                _windows_delete_startup_cmd(app_name=args.app_name)
                print("startup_disabled=true")
                return 0
        except ValueError as exc:
            parser.error(str(exc))

    if args.command == "schedule":
        try:
            _ensure_windows()
            if args.schedule_command == "enable":
                if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", args.time):
                    parser.error("--time must be HH:MM in 24-hour format")
                _windows_upsert_daily_task(
                    task_name=args.task_name,
                    exe_path=args.exe,
                    start_time=args.time,
                    args=args.args,
                )
                print("schedule_enabled=true")
                return 0
            if args.schedule_command == "disable":
                _windows_delete_task(task_name=args.task_name)
                print("schedule_disabled=true")
                return 0
        except ValueError as exc:
            parser.error(str(exc))

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
