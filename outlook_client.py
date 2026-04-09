from __future__ import annotations

import platform
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator, Tuple

from subject_grouper import AttachmentMeta, MailLike


MAIL_ITEM_CLASS = 43


@dataclass(frozen=True)
class SavedAttachment:
    filename: str
    path: Path


class LocalOutlookClient:
    def __init__(self, platform_name: str | None = None, outlook_app: Any | None = None) -> None:
        self._platform_name = platform_name
        self._outlook_app = outlook_app

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        current_platform = (self._platform_name or platform.system()).lower()
        if current_platform != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        app = self._outlook_app or self._create_outlook_application()
        namespace = app.GetNamespace("MAPI")
        selected = self._normalize_folders(folders)

        for root_folder in namespace.Folders:
            yield from self._iter_folder_mails(root_folder, selected=selected, parent_path="")

    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[Path, ...]:
        current_platform = (self._platform_name or platform.system()).lower()
        if current_platform != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        app = self._outlook_app or self._create_outlook_application()
        namespace = app.GetNamespace("MAPI")
        item = namespace.GetItemFromID(message_id)
        attachments = getattr(item, "Attachments", None)
        if attachments is None:
            return ()

        output_dir.mkdir(parents=True, exist_ok=True)
        saved: list[Path] = []
        used_names: set[str] = set()

        count = int(getattr(attachments, "Count", 0))
        for index in range(1, count + 1):
            attachment = attachments.Item(index)
            filename = str(getattr(attachment, "FileName", "attachment.bin") or "attachment.bin").strip() or "attachment.bin"
            sanitized = self._safe_filename(filename)
            unique_name = self._unique_name(sanitized, used_names)
            target = output_dir / unique_name
            attachment.SaveAsFile(str(target))
            saved.append(target)

        return tuple(saved)

    def _create_outlook_application(self) -> Any:
        try:
            from win32com.client import Dispatch  # type: ignore[import-not-found]
        except ImportError as exc:  # pragma: no cover
            raise RuntimeError("pywin32 is required on Windows: pip install pywin32") from exc

        return Dispatch("Outlook.Application")

    def _normalize_folders(self, folders: Tuple[str, ...] | None) -> tuple[str, ...] | None:
        if not folders:
            return None
        normalized = tuple(self._normalize_folder_path(folder) for folder in folders if folder.strip())
        return normalized or None

    def _normalize_folder_path(self, value: str) -> str:
        parts = [part.strip().lower() for part in value.replace("\\", "/").split("/") if part.strip()]
        return "/".join(parts)

    def _path_matches(self, current_path: str, selected: tuple[str, ...] | None) -> bool:
        if selected is None:
            return True

        wrapped_current = f"/{current_path}/"
        return any(
            current_path == target
            or current_path.endswith(f"/{target}")
            or f"/{target}/" in wrapped_current
            for target in selected
        )
    def _iter_folder_mails(
        self,
        folder: Any,
        *,
        selected: tuple[str, ...] | None,
        parent_path: str,
    ) -> Iterator[MailLike]:
        folder_name = str(getattr(folder, "Name", "") or "").strip()
        segment = self._normalize_folder_path(folder_name) if folder_name else ""
        current_path = "/".join(part for part in (parent_path, segment) if part)

        if self._path_matches(current_path, selected):
            for item in folder.Items:
                if getattr(item, "Class", None) != MAIL_ITEM_CLASS:
                    continue

                mail = self._to_maillike(item)
                if mail is not None:
                    yield mail

        for child in folder.Folders:
            yield from self._iter_folder_mails(child, selected=selected, parent_path=current_path)

    def _to_maillike(self, item: Any) -> MailLike | None:
        message_id = str(getattr(item, "EntryID", "") or "").strip()
        if not message_id:
            return None

        subject = str(getattr(item, "Subject", "") or "").strip() or "(no subject)"
        sender = str(getattr(item, "SenderEmailAddress", "") or "").strip() or "unknown"
        recipients_raw = str(getattr(item, "To", "") or "")
        recipients = tuple(
            token.strip()
            for token in recipients_raw.replace(",", ";").split(";")
            if token.strip()
        )

        sent_on = getattr(item, "SentOn", None)
        sent_ts = self._to_unix_timestamp(sent_on)
        attachments = self._extract_attachment_meta(item)
        body_text = str(getattr(item, "Body", "") or "").strip()
        body_html = str(getattr(item, "HTMLBody", "") or "").strip()

        return MailLike(
            message_id=message_id,
            subject=subject,
            sender=sender,
            recipients=recipients,
            sent_ts=sent_ts,
            attachments=attachments,
            body_text=body_text,
            body_html=body_html,
        )

    def _to_unix_timestamp(self, sent_on: Any) -> int:
        if isinstance(sent_on, (int, float)):
            return int(sent_on)
        if isinstance(sent_on, datetime):
            return int(sent_on.timestamp())
        return 0

    def _extract_attachment_meta(self, item: Any) -> Tuple[AttachmentMeta, ...]:
        attachments = getattr(item, "Attachments", None)
        if attachments is None:
            return ()

        count = int(getattr(attachments, "Count", 0))
        result: list[AttachmentMeta] = []
        for index in range(1, count + 1):
            attachment = attachments.Item(index)
            filename = str(getattr(attachment, "FileName", "attachment.bin") or "attachment.bin").strip() or "attachment.bin"
            size_bytes = int(getattr(attachment, "Size", 0) or 0)
            result.append(AttachmentMeta(filename=filename, size_bytes=size_bytes))
        return tuple(result)

    def _safe_filename(self, value: str) -> str:
        invalid = '<>:"/\\|?*\n\r\t'
        cleaned = "".join("_" if ch in invalid else ch for ch in value).strip()
        return cleaned or "attachment.bin"

    def _unique_name(self, filename: str, used_names: set[str]) -> str:
        if filename not in used_names:
            used_names.add(filename)
            return filename

        original = Path(filename)
        stem = original.stem or "attachment"
        suffix = original.suffix
        index = 1

        while True:
            candidate = f"{stem}_{index}{suffix}"
            if candidate not in used_names:
                used_names.add(candidate)
                return candidate
            index += 1
