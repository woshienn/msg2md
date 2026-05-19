from datetime import datetime, timezone
from pathlib import Path

import pytest

from outlook_client import FolderSelectorError, LocalOutlookClient


class _FakeComError(Exception):
    pass


class _FakeMailItem:
    Class = 43

    def __init__(
        self,
        entry_id: str,
        subject: str,
        sender: str,
        to: str,
        ts: int,
        cc: str = "",
        body: str = "",
        html_body: str = "",
        sender_name: str = "",
        sender_obj=None,
        property_accessor=None,
    ):
        self.EntryID = entry_id
        self.Subject = subject
        self.SenderEmailAddress = sender
        self.SenderName = sender_name
        self.Sender = sender_obj
        self.PropertyAccessor = property_accessor
        self.To = to
        self.CC = cc
        self.SentOn = ts
        self.Body = body
        self.HTMLBody = html_body


class _FakeBrokenComMailItem:
    def __getattr__(self, name: str):
        if name in {"Class", "EntryID"}:
            raise _FakeComError("No such interface supported")
        raise AttributeError(name)


class _FakeMailItemWithBrokenAttachmentsProperty(_FakeMailItem):
    @property
    def Attachments(self):
        raise RuntimeError("cannot read attachments")


class _FakeExchangeUser:
    def __init__(self, primary_smtp: str):
        self.PrimarySmtpAddress = primary_smtp


class _FakeSender:
    def __init__(self, exchange_user=None, should_raise: bool = False):
        self._exchange_user = exchange_user
        self._should_raise = should_raise

    def GetExchangeUser(self):
        if self._should_raise:
            raise RuntimeError("cannot get exchange user")
        return self._exchange_user


class _FakePropertyAccessor:
    def __init__(self, value: str = "", should_raise: bool = False):
        self._value = value
        self._should_raise = should_raise

    def GetProperty(self, _proptag: str):
        if self._should_raise:
            raise RuntimeError("cannot get property")
        return self._value


class _FakeItems:
    def __init__(self, items):
        self._items = items
        self.Count = len(items)

    def __iter__(self):
        return iter(self._items)

    def Item(self, index: int):
        return self._items[index - 1]


class _FakeItemsWithBrokenItem:
    def __init__(self, items, broken_index: int):
        self._items = items
        self.Count = len(items)
        self._broken_index = broken_index

    def Item(self, index: int):
        if index == self._broken_index:
            raise _FakeComError("No such interface supported")
        return self._items[index - 1]


class _FakeSortableItems(_FakeItems):
    def __init__(self, items, *, sort_raises: bool = False):
        super().__init__(items)
        self.sort_calls = []
        self._sort_raises = sort_raises

    def Sort(self, field: str, descending: bool):
        self.sort_calls.append((field, descending))
        if self._sort_raises:
            raise _FakeComError("sort failed")
        self._items = sorted(self._items, key=lambda item: item.SentOn, reverse=bool(descending))


class _FakeFolders:
    def __init__(self, folders):
        self._folders = folders

    def __iter__(self):
        return iter(self._folders)


class _FakeFolder:
    def __init__(self, name: str, items=(), folders=()):
        self.Name = name
        self.Items = items if hasattr(items, "Item") else _FakeItems(items)
        self.Folders = _FakeFolders(folders)


class _FakeAttachmentPropertyAccessor:
    def __init__(self, values: dict[str, object] | None = None, should_raise: bool = False):
        self._values = values or {}
        self._should_raise = should_raise

    def GetProperty(self, proptag: str):
        if self._should_raise:
            raise RuntimeError("cannot get property")
        if proptag not in self._values:
            raise RuntimeError("missing property")
        return self._values[proptag]


class _FakeAttachment:
    def __init__(self, filename: str, property_accessor=None):
        self.FileName = filename
        self.Size = 123
        self.saved_to: str | None = None
        self.PropertyAccessor = property_accessor

    def SaveAsFile(self, path: str):
        self.saved_to = path


class _FakeBrokenAttachment:
    saved_to: str | None = None

    @property
    def FileName(self):
        raise RuntimeError("cannot read filename")

    @property
    def Size(self):
        raise RuntimeError("cannot read size")

    def SaveAsFile(self, path: str):
        self.saved_to = path


class _FakeAttachments:
    def __init__(self, attachments):
        self._attachments = attachments
        self.Count = len(attachments)

    def Item(self, index: int):
        return self._attachments[index - 1]


class _FakeAttachmentsWithBrokenCount:
    def Item(self, index: int):
        raise RuntimeError("unexpected")

    @property
    def Count(self):
        raise RuntimeError("cannot read count")


class _FakeAttachmentsWithBrokenItem:
    Count = 1

    def Item(self, index: int):
        raise RuntimeError("cannot get item")


class _FakeItemWithAttachments:
    def __init__(self, attachments):
        self.Attachments = _FakeAttachments(attachments)


class _FakeNamespace:
    def __init__(self, folders, items_by_id=None):
        self.Folders = _FakeFolders(folders)
        self._items_by_id = items_by_id or {}

    def GetItemFromID(self, message_id: str):
        return self._items_by_id[message_id]


class _FakeApp:
    def __init__(self, namespace):
        self._namespace = namespace

    def GetNamespace(self, name):
        assert name == "MAPI"
        return self._namespace


def test_local_outlook_client_raises_on_non_windows():
    client = LocalOutlookClient()

    with pytest.raises(RuntimeError):
        tuple(client.iter_all_mails())


def test_local_outlook_client_yields_maillike_from_nested_folders():
    mail = _FakeMailItem(
        entry_id="m1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com; c@example.com",
        ts=1_700_000_000,
        cc="d@example.com, e@example.com； f@example.com",
    )
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].message_id == "m1"
    assert mails[0].subject == "Topic"
    assert mails[0].sender == "a@example.com"
    assert mails[0].recipients == ("b@example.com", "c@example.com")
    assert mails[0].cc_recipients == ("d@example.com", "e@example.com", "f@example.com")
    assert mails[0].sent_ts == 1_700_000_000




def test_local_outlook_client_resolves_exchange_legacy_sender_to_name_and_smtp():
    mail = _FakeMailItem(
        entry_id="m2",
        subject="Topic",
        sender="/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP (FYDIBOHF23SPDLT)/CN=RECIPIENTS/CN=C4C8A1B4A0C640668A4529296F5FB01C",
        to="b@example.com",
        ts=1_700_000_000,
        sender_name="Alice Chen",
        sender_obj=_FakeSender(exchange_user=_FakeExchangeUser("alice@example.com")),
    )
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].sender == "Alice Chen <alice@example.com>"
    assert not mails[0].sender.startswith("/O=")


def test_local_outlook_client_resolves_exchange_sender_smtp_from_property_accessor():
    mail = _FakeMailItem(
        entry_id="m3",
        subject="Topic",
        sender="/O=EXCHANGELABS/OU=EXCHANGE ADMINISTRATIVE GROUP/CN=RECIPIENTS/CN=ABC",
        to="b@example.com",
        ts=1_700_000_000,
        sender_name="Bob",
        sender_obj=_FakeSender(should_raise=True),
        property_accessor=_FakePropertyAccessor(value="bob@example.com"),
    )
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].sender == "Bob <bob@example.com>"


def test_local_outlook_client_filters_selected_folders():
    inbox_mail = _FakeMailItem(
        entry_id="inbox-1",
        subject="Inbox Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    archive_mail = _FakeMailItem(
        entry_id="archive-1",
        subject="Archive Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )

    inbox = _FakeFolder(name="Inbox", items=(inbox_mail,), folders=())
    archive_2026 = _FakeFolder(name="2026", items=(archive_mail,), folders=())
    archive = _FakeFolder(name="Archive", items=(), folders=(archive_2026,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(inbox, archive))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    mails = tuple(client.iter_all_mails(folders=("Archive/2026",)))

    assert len(mails) == 1
    assert mails[0].message_id == "archive-1"


def test_local_outlook_client_filters_exact_folder_only():
    sub_mail = _FakeMailItem(
        entry_id="sub-1",
        subject="Sub Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_200,
    )
    parent_mail = _FakeMailItem(
        entry_id="parent-1",
        subject="Parent Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_300,
    )

    sub = _FakeFolder(name="Sub", items=(sub_mail,), folders=())
    parent = _FakeFolder(name="Parent", items=(parent_mail,), folders=(sub,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(parent,))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    # Test include_subfolders=True (default, implicit)
    mails = tuple(client.iter_all_mails(folders=("Parent",), include_subfolders=True))
    assert len(mails) == 2
    assert {m.message_id for m in mails} == {"parent-1", "sub-1"}

    # Test include_subfolders=False (exact only)
    mails = tuple(client.iter_all_mails(folders=("Parent",), include_subfolders=False))
    assert len(mails) == 1
    assert mails[0].message_id == "parent-1"


def test_local_outlook_client_raises_for_unmatched_folder_selector():
    inbox = _FakeFolder(name="Inbox", items=(), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(inbox,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    with pytest.raises(FolderSelectorError):
        tuple(client.iter_all_mails(folders=("DoesNotExist",)))


def test_local_outlook_client_raises_for_blank_folder_selector():
    inbox = _FakeFolder(name="Inbox", items=(), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(inbox,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    with pytest.raises(FolderSelectorError):
        tuple(client.iter_all_mails(folders=("   ",)))


def test_local_outlook_client_matches_folder_selector_case_and_separator_insensitive():
    archive_mail = _FakeMailItem(
        entry_id="archive-1",
        subject="Archive Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    archive_2026 = _FakeFolder(name="2026", items=(archive_mail,), folders=())
    archive = _FakeFolder(name="Archive", items=(), folders=(archive_2026,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(archive,))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    mails = tuple(client.iter_all_mails(folders=("archive\\2026",)))

    assert len(mails) == 1
    assert mails[0].message_id == "archive-1"


def test_local_outlook_client_selector_matches_relative_path_when_root_name_collides():
    archive_root = _FakeFolder(name="Archive", items=(), folders=())
    archive_mail = _FakeMailItem(
        entry_id="archive-1",
        subject="Archive Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    archive_2026 = _FakeFolder(name="2026", items=(archive_mail,), folders=())
    nested_archive = _FakeFolder(name="Archive", items=(), folders=(archive_2026,))
    mailbox_root = _FakeFolder(name="Mailbox", items=(), folders=(nested_archive,))

    ns = _FakeNamespace((archive_root, mailbox_root))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    mails = tuple(client.iter_all_mails(folders=("Archive/2026",)))

    assert len(mails) == 1
    assert mails[0].message_id == "archive-1"


def test_local_outlook_client_filters_exact_folder_only():
    sub_mail = _FakeMailItem(
        entry_id="sub-1",
        subject="Sub Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_200,
    )
    parent_mail = _FakeMailItem(
        entry_id="parent-1",
        subject="Parent Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_300,
    )

    sub = _FakeFolder(name="Sub", items=(sub_mail,), folders=())
    parent = _FakeFolder(name="Parent", items=(parent_mail,), folders=(sub,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(parent,))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    # Test include_subfolders=True (default, implicit)
    mails = tuple(client.iter_all_mails(folders=("Parent",), include_subfolders=True))
    assert len(mails) == 2
    assert {m.message_id for m in mails} == {"parent-1", "sub-1"}

    # Test include_subfolders=False (exact only)
    mails = tuple(client.iter_all_mails(folders=("Parent",), include_subfolders=False))
    assert len(mails) == 1
    assert mails[0].message_id == "parent-1"


def test_local_outlook_client_accepts_root_prefixed_selector():
    archive_mail = _FakeMailItem(
        entry_id="archive-1",
        subject="Archive Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    archive_2026 = _FakeFolder(name="2026", items=(archive_mail,), folders=())
    archive = _FakeFolder(name="Archive", items=(), folders=(archive_2026,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(archive,))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    mails = tuple(client.iter_all_mails(folders=("Mailbox/Archive/2026",)))

    assert len(mails) == 1
    assert mails[0].message_id == "archive-1"



def test_local_outlook_client_accepts_root_prefixed_selector():
    archive_mail = _FakeMailItem(
        entry_id="archive-1",
        subject="Archive Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    archive_2026 = _FakeFolder(name="2026", items=(archive_mail,), folders=())
    archive = _FakeFolder(name="Archive", items=(), folders=(archive_2026,))
    root = _FakeFolder(name="Mailbox", items=(), folders=(archive,))

    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)
    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)

    mails = tuple(client.iter_all_mails(folders=("Mailbox/Archive/2026",)))

    assert len(mails) == 1
    assert mails[0].message_id == "archive-1"



def test_local_outlook_client_yields_newest_first_across_items_in_folder():
    older = _FakeMailItem(
        entry_id="old",
        subject="Old",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    newer = _FakeMailItem(
        entry_id="new",
        subject="New",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    newest = _FakeMailItem(
        entry_id="newest",
        subject="Newest",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_200,
    )
    items = _FakeSortableItems((older, newer, newest))
    nested = _FakeFolder(name="Nested", items=items, folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails(newest_first=True))

    assert [mail.message_id for mail in mails] == ["newest", "new", "old"]
    assert items.sort_calls == [("[SentOn]", True)]



def test_local_outlook_client_falls_back_when_sort_raises(monkeypatch):
    older = _FakeMailItem(
        entry_id="old",
        subject="Old",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    newer = _FakeMailItem(
        entry_id="new",
        subject="New",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    items = _FakeSortableItems((older, newer), sort_raises=True)
    nested = _FakeFolder(name="Nested", items=items, folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    import outlook_client as module

    monkeypatch.setattr(module, "_is_com_error", lambda exc: isinstance(exc, _FakeComError))

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails(newest_first=True))

    assert [mail.message_id for mail in mails] == ["old", "new"]
    assert items.sort_calls == [("[SentOn]", True)]



def test_local_outlook_client_skips_items_with_broken_com_interface(monkeypatch):
    good_mail = _FakeMailItem(
        entry_id="good-1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    nested = _FakeFolder(name="Nested", items=(_FakeBrokenComMailItem(), good_mail), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    import outlook_client as module

    monkeypatch.setattr(module, "_is_com_error", lambda exc: isinstance(exc, _FakeComError))

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].message_id == "good-1"



def test_local_outlook_client_skips_broken_item_fetch_and_continues(monkeypatch):
    first_mail = _FakeMailItem(
        entry_id="good-1",
        subject="First",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    second_mail = _FakeMailItem(
        entry_id="good-2",
        subject="Second",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_100,
    )
    items = _FakeItemsWithBrokenItem((first_mail, object(), second_mail), broken_index=2)
    nested = _FakeFolder(name="Nested", items=items, folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    import outlook_client as module

    monkeypatch.setattr(module, "_is_com_error", lambda exc: isinstance(exc, _FakeComError))

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert [mail.message_id for mail in mails] == ["good-1", "good-2"]



def test_local_outlook_client_extracts_text_and_html_body():
    mail = _FakeMailItem(
        entry_id="m1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
        body="plain body",
        html_body="<p>html body</p>",
    )
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert mails[0].body_text == "plain body"
    assert mails[0].body_html == "<p>html body</p>"


def test_local_outlook_client_converts_datetime_sent_on_to_unix_timestamp():
    sent_on = datetime(2026, 4, 16, 12, 0, tzinfo=timezone.utc)
    mail = _FakeMailItem(
        entry_id="m1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=0,
    )
    mail.SentOn = sent_on
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].sent_ts == int(sent_on.timestamp())


def test_local_outlook_client_falls_back_to_zero_for_unsupported_sent_on_type():
    mail = _FakeMailItem(
        entry_id="m1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=0,
    )
    mail.SentOn = object()
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].sent_ts == 0


def test_local_outlook_client_handles_attachment_property_errors_in_metadata():
    class _MailWithBrokenAttachment(_FakeMailItem):
        def __init__(self):
            super().__init__(
                entry_id="m1",
                subject="Topic",
                sender="a@example.com",
                to="b@example.com",
                ts=1_700_000_000,
            )
            self.Attachments = _FakeAttachments((_FakeBrokenAttachment(),))

    mail = _MailWithBrokenAttachment()
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert len(mails[0].attachments) == 1
    assert mails[0].attachments[0].filename == "attachment.bin"
    assert mails[0].attachments[0].size_bytes == 0


def test_local_outlook_client_handles_attachment_collection_count_error():
    class _MailWithBrokenAttachmentCount(_FakeMailItem):
        def __init__(self):
            super().__init__(
                entry_id="m1",
                subject="Topic",
                sender="a@example.com",
                to="b@example.com",
                ts=1_700_000_000,
            )
            self.Attachments = _FakeAttachmentsWithBrokenCount()

    mail = _MailWithBrokenAttachmentCount()
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].attachments == ()


def test_local_outlook_client_handles_attachment_collection_item_error():
    class _MailWithBrokenAttachmentItem(_FakeMailItem):
        def __init__(self):
            super().__init__(
                entry_id="m1",
                subject="Topic",
                sender="a@example.com",
                to="b@example.com",
                ts=1_700_000_000,
            )
            self.Attachments = _FakeAttachmentsWithBrokenItem()

    mail = _MailWithBrokenAttachmentItem()
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].attachments == ()


def test_local_outlook_client_handles_attachments_property_error():
    mail = _FakeMailItemWithBrokenAttachmentsProperty(
        entry_id="m1",
        subject="Topic",
        sender="a@example.com",
        to="b@example.com",
        ts=1_700_000_000,
    )
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].attachments == ()










def test_local_outlook_client_extracts_inline_attachment_metadata():
    accessor = _FakeAttachmentPropertyAccessor(
        {
            "http://schemas.microsoft.com/mapi/proptag/0x3712001F": "<image001.png@abc>",
            "http://schemas.microsoft.com/mapi/proptag/0x3713001F": "cid:image001.png@abc",
            "http://schemas.microsoft.com/mapi/proptag/0x37140003": 4,
        }
    )

    class _MailWithInlineAttachment(_FakeMailItem):
        def __init__(self):
            super().__init__(
                entry_id="m-inline",
                subject="Topic",
                sender="a@example.com",
                to="b@example.com",
                ts=1_700_000_000,
            )
            self.Attachments = _FakeAttachments((_FakeAttachment("diagram.png", property_accessor=accessor),))

    mail = _MailWithInlineAttachment()
    nested = _FakeFolder(name="Nested", items=(mail,), folders=())
    root = _FakeFolder(name="Mailbox", items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert mails[0].attachments[0].content_id == "<image001.png@abc>"
    assert mails[0].attachments[0].content_location == "cid:image001.png@abc"
    assert mails[0].attachments[0].is_inline is True


def test_local_outlook_client_save_attachments_returns_empty_tuple_for_no_attachments(tmp_path: Path):
    item = _FakeItemWithAttachments(())
    ns = _FakeNamespace((), items_by_id={"m1": item})
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    target_dir = tmp_path / "downloads"
    saved = client.save_attachments("m1", target_dir)

    assert saved == ()
    assert not target_dir.exists()


def test_local_outlook_client_save_attachments_deduplicates_names_and_returns_absolute_paths(tmp_path: Path):
    attachments = (
        _FakeAttachment("report.pdf"),
        _FakeAttachment("report.pdf"),
        _FakeAttachment("report.pdf"),
    )
    item = _FakeItemWithAttachments(attachments)
    ns = _FakeNamespace((), items_by_id={"m1": item})
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    saved = client.save_attachments("m1", tmp_path / "downloads")

    assert tuple(attachment.path.name for attachment in saved) == ("report.pdf", "report_1.pdf", "report_2.pdf")
    assert all(attachment.path.is_absolute() for attachment in saved)
    assert all(attachment.path.parent == (tmp_path / "downloads").resolve() for attachment in saved)
    assert tuple(Path(att.saved_to or "").name for att in attachments) == (
        "report.pdf",
        "report_1.pdf",
        "report_2.pdf",
    )


def test_local_outlook_client_save_attachments_returns_inline_metadata(tmp_path: Path):
    attachments = (
        _FakeAttachment(
            "diagram.png",
            property_accessor=_FakeAttachmentPropertyAccessor(
                {
                    "http://schemas.microsoft.com/mapi/proptag/0x3712001F": "<image001.png@abc>",
                    "http://schemas.microsoft.com/mapi/proptag/0x37140003": 4,
                }
            ),
        ),
    )
    item = _FakeItemWithAttachments(attachments)
    ns = _FakeNamespace((), items_by_id={"m1": item})
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    saved = client.save_attachments("m1", tmp_path / "downloads")

    assert saved[0].path.name == "diagram.png"
    assert saved[0].content_id == "<image001.png@abc>"
    assert saved[0].is_inline is True


def test_local_outlook_client_safe_filename_truncates_long_names():
    client = LocalOutlookClient(platform_name="Windows")

    filename = client._safe_filename("a" * 300 + ".pdf")

    assert filename.endswith(".pdf")
    assert len(filename) <= 120
