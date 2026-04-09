from __future__ import annotations

import argparse
import hashlib
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, Iterable, Iterator, Protocol, Tuple

from attachment_fetcher import FetchStats, fetch_attachments
from attachment_indexer import AttachmentIndex
from markdown_renderer import GroupedMail, render_group_markdown
from outlook_client import FolderSelectorError, LocalOutlookClient
from state_store import StateStore
from subject_grouper import MailLike, group_key, normalize_subject


class MailSource(Protocol):
    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]: ...


@dataclass(frozen=True)
class ExportStats:
    total: int
    exported: int
    skipped: int
    files_written: int


@dataclass(frozen=True)
class FakeMailSource:
    mails: Tuple[MailLike, ...]

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        return iter(self.mails)


MAX_FILENAME_LEN = 120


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


def _parse_date_to_ts(value: str, *, end_of_day: bool = False) -> int:
    parsed = datetime.strptime(value, "%Y-%m-%d")
    if end_of_day:
        parsed = parsed.replace(hour=23, minute=59, second=59)
    return int(parsed.replace(tzinfo=timezone.utc).timestamp())


def export_all(
    output_dir: Path,
    state_path: Path,
    index_path: Path,
    source: MailSource,
    since_ts: int | None = None,
    until_ts: int | None = None,
    folders: Tuple[str, ...] | None = None,
) -> ExportStats:
    store = StateStore(state_path)
    index = AttachmentIndex(index_path)
    group_state: Dict[str, Dict[str, object]] = {}
    grouped: Dict[str, list[MailLike]] = {}

    total = 0
    exported = 0
    skipped = 0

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

        key = group_key(mail, group_state)
        existing = grouped.get(key, [])
        grouped[key] = [*existing, mail]
        store.mark_processed(mail.message_id, key)
        index.add_message(mail.message_id, key, normalize_subject(mail.subject))
        exported += 1

    output_dir.mkdir(parents=True, exist_ok=True)
    files_written = 0

    for key, mails in grouped.items():
        subject = normalize_subject(mails[0].subject)
        payload = GroupedMail(group_key=key, subject=subject, mails=tuple(mails))
        content = render_group_markdown(payload)
        file_path = output_dir / f"{_safe_filename(key)}.md"
        file_path.write_text(content, encoding="utf-8")
        files_written += 1

    return ExportStats(
        total=total,
        exported=exported,
        skipped=skipped,
        files_written=files_written,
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
    export_parser.add_argument("--since", required=False, help="Start date YYYY-MM-DD (UTC 00:00:00 inclusive)")
    export_parser.add_argument("--until", required=False, help="End date YYYY-MM-DD (UTC 23:59:59 inclusive)")
    export_parser.add_argument("--folders", nargs="+", required=False, help="Only export selected Outlook folders (name or path)")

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
            since_ts = _parse_date_to_ts(args.since) if args.since else None
            until_ts = _parse_date_to_ts(args.until, end_of_day=True) if args.until else None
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
            )
        except FolderSelectorError as exc:
            parser.error(str(exc))
        print(
            f"total={stats.total} exported={stats.exported} skipped={stats.skipped} files={stats.files_written}"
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
