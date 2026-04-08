from __future__ import annotations

import platform
from dataclasses import dataclass
from typing import Iterator

from subject_grouper import MailLike


class LocalOutlookClient:
    def iter_all_mails(self) -> Iterator[MailLike]:
        if platform.system().lower() != "windows":
            raise RuntimeError("LocalOutlookClient requires Windows with Outlook installed")

        raise NotImplementedError(
            "Windows Outlook integration is not implemented yet; use FakeMailSource for tests"
        )
