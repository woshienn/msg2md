from __future__ import annotations

import platform
from datetime import datetime
from typing import Any, Iterator

from subject_grouper import MailLike


MAIL_ITEM_CLASS = 43


class LocalOutlookClient:
    def __init__(self, platform_name: str | None = None, outlook_app: Any | None = None) -> None:
        self._platform_name = platform_name
        self._outlook_app = outlook_app

    def iter_all_mails(self) -> Iterator[MailLike]:
        current_platform = (self._platform_name or platform.system()).lower()
        if current_platform != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        app = self._outlook_app or self._create_outlook_application()
        namespace = app.GetNamespace("MAPI")

        for root_folder in namespace.Folders:
            yield from self._iter_folder_mails(root_folder)

    def _create_outlook_application(self) -> Any:
        try:
            from win32com.client import Dispatch  # type: ignore[import-not-found]
        except ImportError as exc:  # pragma: no cover
            raise RuntimeError("pywin32 is required on Windows: pip install pywin32") from exc

        return Dispatch("Outlook.Application")

    def _iter_folder_mails(self, folder: Any) -> Iterator[MailLike]:
        for item in folder.Items:
            if getattr(item, "Class", None) != MAIL_ITEM_CLASS:
                continue

            mail = self._to_maillike(item)
            if mail is not None:
                yield mail

        for child in folder.Folders:
            yield from self._iter_folder_mails(child)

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

        return MailLike(
            message_id=message_id,
            subject=subject,
            sender=sender,
            recipients=recipients,
            sent_ts=sent_ts,
        )

    def _to_unix_timestamp(self, sent_on: Any) -> int:
        if isinstance(sent_on, (int, float)):
            return int(sent_on)
        if isinstance(sent_on, datetime):
            return int(sent_on.timestamp())
        return 0
