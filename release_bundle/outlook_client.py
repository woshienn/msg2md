from __future__ import annotations

import hashlib
import platform
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator, Tuple

try:
    import pywintypes  # type: ignore[import-not-found]
except ImportError:  # pragma: no cover
    pywintypes = None

from subject_grouper import AttachmentMeta, MailLike


MAIL_ITEM_CLASS = 43
_SENDER_SMTP_MAPI_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
_ATTACHMENT_CONTENT_ID_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
_ATTACHMENT_CONTENT_LOCATION_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x3713001F"
_ATTACHMENT_FLAGS_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
_ATTACHMENT_HIDDEN_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"


def _is_com_error(exc: Exception) -> bool:
    if pywintypes is None:
        return False
    return isinstance(exc, pywintypes.com_error)


class FolderSelectorError(ValueError):
    pass


@dataclass(frozen=True)
class SavedAttachment:
    filename: str
    path: Path
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


class LocalOutlookClient:
    def __init__(self, platform_name: str | None = None, outlook_app: Any | None = None) -> None:
        self._platform_name = platform_name
        self._outlook_app = outlook_app

    def iter_all_mails(
        self,
        folders: Tuple[str, ...] | None = None,
        newest_first: bool = False,
        include_subfolders: bool = True,
        since_ts: int | None = None,
        until_ts: int | None = None,
    ) -> Iterator[MailLike]:
        current_platform = (self._platform_name or platform.system()).lower()
        if current_platform != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        app = self._outlook_app or self._create_outlook_application()
        namespace = app.GetNamespace("MAPI")
        selected = self._normalize_folders(folders)
        root_folders = tuple(namespace.Folders)
        root_names = tuple(
            self._normalize_folder_path(str(getattr(root, "Name", "") or ""))
            for root in root_folders
        )

        if selected is not None:
            has_match = any(
                self._has_folder_match(
                    root,
                    selected=selected,
                    parent_path="",
                    root_names=root_names,
                    include_subfolders=include_subfolders,
                )
                for root in root_folders
            )
            if not has_match:
                raise FolderSelectorError(f"No Outlook folders matched selectors: {', '.join(folders or ())}")

        for root_folder in root_folders:
            yield from self._iter_folder_mails(
                root_folder,
                selected=selected,
                parent_path="",
                root_names=root_names,
                newest_first=newest_first,
                include_subfolders=include_subfolders,
                since_ts=since_ts,
                until_ts=until_ts,
            )

    def save_attachments(self, message_id: str, output_dir: Path) -> Tuple[SavedAttachment, ...]:
        current_platform = (self._platform_name or platform.system()).lower()
        if current_platform != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        app = self._outlook_app or self._create_outlook_application()
        namespace = app.GetNamespace("MAPI")
        item = namespace.GetItemFromID(message_id)
        attachments = getattr(item, "Attachments", None)
        if attachments is None:
            return ()

        resolved_output_dir = output_dir.resolve()
        saved: list[SavedAttachment] = []
        used_names: set[str] = set()

        count = int(getattr(attachments, "Count", 0))
        if count <= 0:
            return ()

        resolved_output_dir.mkdir(parents=True, exist_ok=True)
        for index in range(1, count + 1):
            attachment = attachments.Item(index)
            filename = str(getattr(attachment, "FileName", "attachment.bin") or "attachment.bin").strip() or "attachment.bin"
            sanitized = self._safe_filename(filename)
            unique_name = self._unique_name(sanitized, used_names)
            target = resolved_output_dir / unique_name
            attachment.SaveAsFile(str(target))
            saved.append(
                SavedAttachment(
                    filename=unique_name,
                    path=target,
                    content_id=self._attachment_property(attachment, _ATTACHMENT_CONTENT_ID_PROPTAG),
                    content_location=self._attachment_property(attachment, _ATTACHMENT_CONTENT_LOCATION_PROPTAG),
                    is_inline=self._attachment_is_inline(attachment),
                )
            )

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
        if not normalized:
            raise FolderSelectorError("Folder selectors cannot be blank")
        return normalized

    def _normalize_folder_path(self, value: str) -> str:
        parts = [part.strip().lower() for part in value.replace("\\", "/").split("/") if part.strip()]
        return "/".join(parts)

    def _path_matches(
        self,
        current_path: str,
        selected: tuple[str, ...] | None,
        root_names: tuple[str, ...],
        include_subfolders: bool,
    ) -> bool:
        if selected is None:
            return True

        current_parts = [part for part in current_path.split("/") if part]
        if not current_parts:
            return False

        for target in selected:
            target_parts = [part for part in target.split("/") if part]
            if not target_parts:
                continue

            anchored = target_parts[0] in root_names
            if anchored and len(current_parts) == len(target_parts):
                if current_parts == target_parts:
                    return True
                continue

            if not include_subfolders:
                if len(current_parts) >= len(target_parts):
                    if current_parts[-len(target_parts) :] == target_parts:
                        return True
                continue

            if anchored and len(current_parts) >= len(target_parts):
                if current_parts[: len(target_parts)] == target_parts:
                    return True

            max_start = len(current_parts) - len(target_parts)
            for start in range(max_start + 1):
                if current_parts[start : start + len(target_parts)] == target_parts:
                    return True

        return False

    def _has_folder_match(
        self,
        folder: Any,
        *,
        selected: tuple[str, ...],
        parent_path: str,
        root_names: tuple[str, ...],
        include_subfolders: bool,
    ) -> bool:
        folder_name = str(getattr(folder, "Name", "") or "").strip()
        segment = self._normalize_folder_path(folder_name) if folder_name else ""
        current_path = "/".join(part for part in (parent_path, segment) if part)

        if self._path_matches(current_path, selected, root_names, include_subfolders):
            return True

        return any(
            self._has_folder_match(
                child,
                selected=selected,
                parent_path=current_path,
                root_names=root_names,
                include_subfolders=include_subfolders,
            )
            for child in folder.Folders
        )

    def _iter_folder_mails(
        self,
        folder: Any,
        *,
        selected: tuple[str, ...] | None,
        parent_path: str,
        root_names: tuple[str, ...],
        newest_first: bool,
        include_subfolders: bool,
        since_ts: int | None,
        until_ts: int | None,
    ) -> Iterator[MailLike]:
        folder_name = str(getattr(folder, "Name", "") or "").strip()
        segment = self._normalize_folder_path(folder_name) if folder_name else ""
        current_path = "/".join(part for part in (parent_path, segment) if part)

        if self._path_matches(current_path, selected, root_names, include_subfolders):
            for item in self._iter_folder_items(
                folder,
                newest_first=newest_first,
                since_ts=since_ts,
                until_ts=until_ts,
            ):
                try:
                    item_class = getattr(item, "Class", None)
                except Exception as exc:
                    if _is_com_error(exc):
                        continue
                    raise
                if item_class != MAIL_ITEM_CLASS:
                    continue

                try:
                    mail = self._to_maillike(item)
                except Exception as exc:
                    if _is_com_error(exc):
                        continue
                    raise
                if mail is not None:
                    yield mail

        # Only recurse if we want subfolders,
        # OR if we haven't found an exact match for this path yet
        if include_subfolders or not self._path_matches(current_path, selected, root_names, True):
            for child in folder.Folders:
                yield from self._iter_folder_mails(
                    child,
                    selected=selected,
                    parent_path=current_path,
                    root_names=root_names,
                    newest_first=newest_first,
                    include_subfolders=include_subfolders,
                    since_ts=since_ts,
                    until_ts=until_ts,
                )

    def _iter_folder_items(
        self,
        folder: Any,
        *,
        newest_first: bool = False,
        since_ts: int | None = None,
        until_ts: int | None = None,
    ) -> Iterator[Any]:
        try:
            items = getattr(folder, "Items", None)
        except Exception:
            return
        if items is None:
            return

        if newest_first:
            try:
                sort_items = getattr(folder, "Items", None)
            except Exception:
                sort_items = None
            if sort_items is not None:
                try:
                    if since_ts is not None or until_ts is not None:
                        restricted = self._restrict_items_by_date(sort_items, since_ts=since_ts, until_ts=until_ts)
                        if restricted is not None:
                            sort_items = restricted
                    if hasattr(sort_items, "Sort"):
                        sort_items.Sort("[SentOn]", True)
                    items = sort_items
                except Exception as exc:
                    if not _is_com_error(exc):
                        raise

        try:
            count = int(getattr(items, "Count", 0))
        except Exception:
            try:
                yield from items
            except Exception as exc:
                if _is_com_error(exc):
                    return
                raise
            return

        for index in range(1, count + 1):
            try:
                yield items.Item(index)
            except Exception as exc:
                if _is_com_error(exc):
                    continue
                raise

    def _to_maillike(self, item: Any) -> MailLike | None:
        message_id = str(getattr(item, "EntryID", "") or "").strip()
        if not message_id:
            return None

        subject = str(getattr(item, "Subject", "") or "").strip() or "(no subject)"
        sender = self._resolve_sender(item)
        recipients_raw = str(getattr(item, "To", "") or "")
        recipients = self._split_recipients(recipients_raw)
        cc_raw = str(getattr(item, "CC", "") or "")
        cc_recipients = self._split_recipients(cc_raw)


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
            cc_recipients=cc_recipients,
            attachments=attachments,
            body_text=body_text,
            body_html=body_html,
        )

    def _resolve_sender(self, item: Any) -> str:
        sender_email = str(getattr(item, "SenderEmailAddress", "") or "").strip()
        if sender_email and not self._is_exchange_legacy_dn(sender_email):
            return sender_email

        sender_name = str(getattr(item, "SenderName", "") or "").strip()
        sender_smtp = self._resolve_sender_smtp(item)

        if sender_name and sender_smtp:
            return f"{sender_name} <{sender_smtp}>"
        if sender_smtp:
            return sender_smtp
        if sender_name:
            return sender_name
        if sender_email:
            return sender_email
        return "unknown"

    def _resolve_sender_smtp(self, item: Any) -> str:
        try:
            sender = getattr(item, "Sender", None)
        except Exception:
            sender = None

        if sender is not None:
            try:
                exchange_user = sender.GetExchangeUser()
            except Exception:
                exchange_user = None
            if exchange_user is not None:
                primary_smtp = str(getattr(exchange_user, "PrimarySmtpAddress", "") or "").strip()
                if primary_smtp:
                    return primary_smtp

        try:
            accessor = getattr(item, "PropertyAccessor", None)
        except Exception:
            accessor = None
        if accessor is None:
            return ""

        try:
            smtp_value = accessor.GetProperty(_SENDER_SMTP_MAPI_PROPTAG)
        except Exception:
            return ""

        return str(smtp_value or "").strip()

    def _is_exchange_legacy_dn(self, value: str) -> bool:
        return value.strip().upper().startswith("/O=")

    def _to_unix_timestamp(self, sent_on: Any) -> int:
        if isinstance(sent_on, (int, float)):
            return int(sent_on)
        if isinstance(sent_on, datetime):
            return int(sent_on.timestamp())
        return 0

    def _datetime_for_outlook_filter(self, ts: int) -> datetime:
        return datetime.fromtimestamp(ts)

    def _restrict_items_by_date(
        self,
        items: Any,
        *,
        since_ts: int | None,
        until_ts: int | None,
    ) -> Any | None:
        if not hasattr(items, "Restrict"):
            return None

        clauses: list[str] = []
        if since_ts is not None:
            since_value = self._datetime_for_outlook_filter(since_ts).strftime("%m/%d/%Y %I:%M %p")
            clauses.append(f"[SentOn] >= '{since_value}'")
        if until_ts is not None:
            until_value = self._datetime_for_outlook_filter(until_ts).strftime("%m/%d/%Y %I:%M %p")
            clauses.append(f"[SentOn] <= '{until_value}'")
        if not clauses:
            return None

        return items.Restrict(" AND ".join(clauses))

    def _split_recipients(self, raw: str) -> Tuple[str, ...]:
        normalized = raw.replace("；", ";").replace(",", ";")
        return tuple(token.strip() for token in normalized.split(";") if token.strip())

    def _extract_attachment_meta(self, item: Any) -> Tuple[AttachmentMeta, ...]:
        try:
            attachments = getattr(item, "Attachments", None)
        except Exception:
            return ()
        if attachments is None:
            return ()

        try:
            count = int(getattr(attachments, "Count", 0))
        except Exception:
            return ()

        result: list[AttachmentMeta] = []
        for index in range(1, count + 1):
            try:
                attachment = attachments.Item(index)
            except Exception:
                continue
            try:
                raw_filename = getattr(attachment, "FileName", "attachment.bin")
                filename = str(raw_filename or "attachment.bin").strip() or "attachment.bin"
            except Exception:
                filename = "attachment.bin"

            try:
                raw_size = getattr(attachment, "Size", 0)
                size_bytes = int(raw_size or 0)
            except Exception:
                size_bytes = 0

            result.append(
                AttachmentMeta(
                    filename=filename,
                    size_bytes=size_bytes,
                    content_id=self._attachment_property(attachment, _ATTACHMENT_CONTENT_ID_PROPTAG),
                    content_location=self._attachment_property(attachment, _ATTACHMENT_CONTENT_LOCATION_PROPTAG),
                    is_inline=self._attachment_is_inline(attachment),
                )
            )
        return tuple(result)

    def _attachment_property(self, attachment: Any, proptag: str) -> str | None:
        try:
            accessor = getattr(attachment, "PropertyAccessor", None)
        except Exception:
            accessor = None
        if accessor is None:
            return None
        try:
            value = accessor.GetProperty(proptag)
        except Exception:
            return None
        normalized = str(value or "").strip()
        return normalized or None

    def _attachment_is_inline(self, attachment: Any) -> bool:
        flags = self._attachment_property(attachment, _ATTACHMENT_FLAGS_PROPTAG)
        hidden = self._attachment_property(attachment, _ATTACHMENT_HIDDEN_PROPTAG)
        try:
            return bool(int(flags or "0") & 0x4) or str(hidden or "").lower() == "true"
        except ValueError:
            return str(hidden or "").lower() == "true"

    def _safe_filename(self, value: str) -> str:
        invalid = '<>:"/\\|?*\n\r\t'
        cleaned = "".join("_" if ch in invalid else ch for ch in value).strip()
        compact = " ".join(cleaned.split()) or "attachment.bin"

        if len(compact) <= 120:
            return compact

        original = Path(compact)
        suffix = original.suffix[:20]
        stem = original.stem or "attachment"
        digest = hashlib.sha1(compact.encode("utf-8")).hexdigest()[:10]
        keep = max(1, 120 - len(suffix) - 11)
        return f"{stem[:keep]}_{digest}{suffix}"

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
