from __future__ import annotations

import argparse
import hashlib
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, Iterable, Iterator, Protocol, Tuple

from attachment_fetcher import FetchStats, fetch_attachments
from attachment_indexer import AttachmentIndex
from markdown_renderer import GroupedMail, render_group_markdown, _split_embedded_mail_segments
from outlook_client import FolderSelectorError, LocalOutlookClient
from state_store import StateStore
from subject_grouper import MailLike, group_key, normalize_subject


class MailSource(Protocol):
    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]: ...


class AttachmentSource(Protocol):
    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[Path, ...]: ...


@dataclass(frozen=True)
class ExportStats:
    total: int
    exported: int
    skipped: int
    files_written: int
    attachments_downloaded: int = 0


@dataclass(frozen=True)
class FakeMailSource:
    mails: Tuple[MailLike, ...]

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        return iter(self.mails)


MAX_FILENAME_LEN = 120
ATTACHMENT_DIR_NAME = "_attachments"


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


def _attachment_message_dir_name(message_id: str) -> str:
    digest = hashlib.sha1(message_id.encode("utf-8")).hexdigest()[:16]
    return f"m_{digest}"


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
) -> ExportStats:
    store = StateStore(state_path)
    index = AttachmentIndex(index_path)
    group_state: Dict[str, Dict[str, object]] = {}
    grouped: Dict[str, list[MailLike]] = {}

    total = 0
    exported = 0
    skipped = 0
    pending_index_rows: list[tuple[str, str, str]] = []
    seen_message_ids: set[str] = set()

    for mail in source.iter_all_mails(folders=folders):
        total += 1

        if since_ts is not None and mail.sent_ts < since_ts:
            skipped += 1
            continue

        if until_ts is not None and mail.sent_ts > until_ts:
            skipped += 1
            continue

        if store.is_processed(mail.message_id):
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

    for key, mails in grouped.items():
        sorted_mails = tuple(sorted(mails, key=lambda m: m.sent_ts))
        subject = normalize_subject(sorted_mails[0].subject)
        subject_dir = output_dir / _safe_filename(key)
        subject_dir.mkdir(parents=True, exist_ok=True)
        resolved_subject_dir = subject_dir.resolve()

        attachment_links: Dict[str, Tuple[str, ...]] = {}

        if with_attachments and attachment_source is not None:
            attachment_root = subject_dir / ATTACHMENT_DIR_NAME
            for mail in sorted_mails:
                message_dir = (attachment_root / _attachment_message_dir_name(mail.message_id)).resolve()
                saved = attachment_source.save_attachments(mail.message_id, message_dir)
                attachments_downloaded += len(saved)
                if saved:
                    attachment_links[mail.message_id] = tuple(
                        str((path if path.is_absolute() else message_dir / path).resolve().relative_to(resolved_subject_dir)).replace("\\", "/")
                        for path in saved
                    )

        payload = GroupedMail(group_key=key, subject=subject, mails=sorted_mails)
        rendered_mails = _rendered_mail_range(sorted_mails, timezone_mode=timezone_mode)
        content = render_group_markdown(
            payload,
            timezone_mode=timezone_mode,
            attachment_links_by_message_id=attachment_links,
        )
        for old_md in subject_dir.glob("*.md"):
            old_md.unlink()
        file_path = subject_dir / _date_range_md_filename(rendered_mails, timezone_mode=timezone_mode)
        file_path.write_text(content, encoding="utf-8")
        files_written += 1

    store.mark_processed_many((message_id, key) for message_id, key, _ in pending_index_rows)
    index.add_messages(pending_index_rows)

    return ExportStats(
        total=total,
        exported=exported,
        skipped=skipped,
        files_written=files_written,
        attachments_downloaded=attachments_downloaded,
    )


def fetch_attachments_on_demand(
    output_dir: Path,
    index_path: Path,
    source: LocalOutlookClient,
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
    export_parser.add_argument("--timezone", choices=("local", "utc"), default="local")
    export_parser.add_argument("--with-attachments", action="store_true", help="Download attachments during export")

    fetch_parser = sub.add_parser("fetch-attachments", help="Download attachments on demand")
    fetch_parser.add_argument("--output", required=True, type=Path)
    fetch_parser.add_argument("--index", required=True, type=Path)
    fetch_parser.add_argument("--by", required=True, choices=("message-id", "subject-file"))
    fetch_parser.add_argument("--value", required=True)

    return parser


def main(argv: Iterable[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)

    if args.command == "export":
        try:
            since_ts = _parse_date_to_ts(args.since, timezone_mode=args.timezone) if args.since else None
            until_ts = _parse_date_to_ts(args.until, end_of_day=True, timezone_mode=args.timezone) if args.until else None
        except ValueError as exc:
            parser.error(str(exc))

        if since_ts is not None and until_ts is not None and since_ts > until_ts:
            parser.error("--since must be less than or equal to --until")
        folders = tuple(args.folders) if args.folders else None
        try:
            stats = export_all(
                output_dir=args.output,
                state_path=args.state,
                index_path=args.index,
                source=LocalOutlookClient(),
                since_ts=since_ts,
                until_ts=until_ts,
                folders=folders,
                timezone_mode=args.timezone,
                with_attachments=args.with_attachments,
            )
        except FolderSelectorError as exc:
            parser.error(str(exc))
        print(
            f"total={stats.total} exported={stats.exported} skipped={stats.skipped} files={stats.files_written} attachments={stats.attachments_downloaded}"
        )
        return 0

    if args.command == "fetch-attachments":
        stats = fetch_attachments_on_demand(
            output_dir=args.output,
            index_path=args.index,
            source=LocalOutlookClient(),
            by=args.by,
            value=args.value,
        )
        print(f"requested={stats.requested} downloaded={stats.downloaded}")
        return 0

    return 1


if __name__ == "__main__":
    raise SystemExit(main())
