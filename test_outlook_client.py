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
    def __init__(self, items=(), folders=()):
        self.Items = _FakeItems(items)
        self.Folders = _FakeFolders(folders)


class _FakeNamespace:
    def __init__(self, folders):
        self.Folders = _FakeFolders(folders)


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
    nested = _FakeFolder(items=(mail,), folders=())
    root = _FakeFolder(items=(), folders=(nested,))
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
    nested = _FakeFolder(items=(mail,), folders=())
    root = _FakeFolder(items=(), folders=(nested,))
    ns = _FakeNamespace((root,))
    app = _FakeApp(ns)

    client = LocalOutlookClient(platform_name="Windows", outlook_app=app)
    mails = tuple(client.iter_all_mails())

    assert mails[0].body_text == "plain body"
    assert mails[0].body_html == "<p>html body</p>"
