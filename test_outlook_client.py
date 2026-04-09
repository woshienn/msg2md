import pytest

from outlook_client import LocalOutlookClient


class _FakeMailItem:
    Class = 43

    def __init__(
        self,
        entry_id: str,
        subject: str,
        sender: str,
        to: str,
        ts: int,
        body: str = "",
        html_body: str = "",
    ):
        self.EntryID = entry_id
        self.Subject = subject
        self.SenderEmailAddress = sender
        self.To = to
        self.SentOn = ts
        self.Body = body
        self.HTMLBody = html_body


class _FakeItems:
    def __init__(self, items):
        self._items = items

    def __iter__(self):
        return iter(self._items)


class _FakeFolders:
    def __init__(self, folders):
        self._folders = folders

    def __iter__(self):
        return iter(self._folders)


class _FakeFolder:
    def __init__(self, name: str, items=(), folders=()):
        self.Name = name
        self.Items = _FakeItems(items)
        self.Folders = _FakeFolders(folders)


class _FakeAttachment:
    def __init__(self, filename: str):
        self.FileName = filename
        self.saved_to: str | None = None

    def SaveAsFile(self, path: str):
        self.saved_to = path


class _FakeAttachments:
    def __init__(self, attachments):
        self._attachments = attachments
        self.Count = len(attachments)

    def Item(self, index: int):
        return self._attachments[index - 1]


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
    assert mails[0].sent_ts == 1_700_000_000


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


def test_local_outlook_client_save_attachments_uses_unique_names(tmp_path):
    a1 = _FakeAttachment("report.pdf")
    a2 = _FakeAttachment("report.pdf")
    a3 = _FakeAttachment("report.pdf")
    item = _FakeItemWithAttachments((a1, a2, a3))
    ns = _FakeNamespace((), items_by_id={"m1": item})
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    saved = client.save_attachments("m1", tmp_path)

    assert len(saved) == 3
    assert saved[0].name == "report.pdf"
    assert saved[1].name == "report_1.pdf"
    assert saved[2].name == "report_2.pdf"
