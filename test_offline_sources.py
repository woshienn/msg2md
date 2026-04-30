from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path

import pytest

from offline_sources import MsgFileSource, PstFileSource, _decode_msg_text, _parse_ts, _safe_name, _split_addresses, _stable_message_id


class _FakePstAttachment:
    def __init__(self, name: str, data: bytes):
        self._name = name
        self.data = data

    def get_filename(self):
        return self._name


class _FakePstMessage:
    def __init__(self, subject: str, delivery_time, attachments=()):
        self.subject = subject
        self.sender_name = "Sender"
        self.sender_email_address = "sender@example.com"
        self.display_to = "to@example.com"
        self.display_cc = "cc@example.com"
        self.delivery_time = delivery_time
        self.plain_text_body = "body"
        self.html_body = "<p>body</p>"
        self._attachments = tuple(attachments)
        self.number_of_attachments = len(self._attachments)

    def get_attachment(self, index: int):
        return self._attachments[index]


class _FakePstFolder:
    def __init__(self, name: str, messages=(), folders=()):
        self.name = name
        self._messages = tuple(messages)
        self._folders = tuple(folders)
        self.number_of_sub_messages = len(self._messages)
        self.number_of_sub_folders = len(self._folders)

    def get_sub_message(self, index: int):
        return self._messages[index]

    def get_sub_folder(self, index: int):
        return self._folders[index]


class _FakePstFile:
    root = None

    def open(self, path: str):
        self.path = path

    def close(self):
        return None

    def get_root_folder(self):
        return self.root


class _FakePypffModule:
    def file(self):
        return _FakePstFile()


def test_split_addresses_supports_semicolon_and_comma():
    assert _split_addresses("a@example.com; b@example.com, c@example.com") == (
        "a@example.com",
        "b@example.com",
        "c@example.com",
    )


def test_parse_ts_supports_datetime_and_rfc822():
    dt = datetime(2026, 4, 1, tzinfo=timezone.utc)
    assert _parse_ts(dt) == int(dt.timestamp())
    assert _parse_ts("Wed, 01 Apr 2026 00:00:00 +0000") == int(dt.timestamp())


def test_safe_name_replaces_invalid_characters():
    assert _safe_name('a<>:"/\\|?*\n.txt') == "_____.txt"


def test_decode_msg_text_decodes_escaped_byte_sequences():
    text = "\\xe5\\x88\\x9a"
    assert _decode_msg_text(text) == "刚"


def test_decode_msg_text_decodes_escaped_byte_sequences_inside_multiline_text():
    text = "hello\n\\xe5\\x88\\x9a\nworld"
    assert _decode_msg_text(text) == "hello\n刚\nworld"


def test_decode_msg_text_keeps_literal_escape_text():
    text = "path C:\\xZZ and 中文"
    assert _decode_msg_text(text) == text


def test_decode_msg_text_keeps_single_literal_hex_escape():
    text = "literal \\x41 token"
    assert _decode_msg_text(text) == text


def test_decode_msg_text_keeps_windows_like_literal_hex_path():
    text = "C:\\x86\\app"
    assert _decode_msg_text(text) == text


def test_decode_msg_text_keeps_real_newlines():
    text = "line1\nline2"
    assert _decode_msg_text(text) == "line1\nline2"


def test_stable_message_id_uses_fallback_hash_when_missing():
    value = _stable_message_id(None, "seed")
    assert value.startswith("offline-")
    assert len(value) == len("offline-") + 16


def test_msg_source_accepts_single_msg_file(monkeypatch, tmp_path: Path):
    msg_path = tmp_path / "sample.msg"
    msg_path.write_text("msg", encoding="utf-8")

    class _FakeMessage:
        attachments = ()
        message_id = ""
        subject = "Subject"
        sender = "Sender"
        to = "to@example.com"
        cc = ""
        date = datetime(2026, 4, 1, tzinfo=timezone.utc)
        body = "body"
        htmlBody = "<p>body</p>"

        def close(self):
            return None

    class _FakeExtractMsg:
        @staticmethod
        def Message(_path: str):
            return _FakeMessage()

    monkeypatch.setattr("offline_sources._import_extract_msg", lambda: _FakeExtractMsg())

    source = MsgFileSource(msg_path)
    mails = tuple(source.iter_all_mails())

    assert len(mails) == 1
    assert mails[0].subject == "Subject"


def test_msg_source_marks_content_location_attachment_inline(monkeypatch, tmp_path: Path):
    msg_path = tmp_path / "sample.msg"
    msg_path.write_text("msg", encoding="utf-8")

    class _FakeAttachment:
        longFilename = "inline.png"
        filename = "inline.png"
        data = b"png"
        cid = None
        contentLocation = "inline.png"

    class _FakeMessage:
        attachments = (_FakeAttachment(),)
        message_id = ""
        subject = "Subject"
        sender = "Sender"
        to = "to@example.com"
        cc = ""
        date = datetime(2026, 4, 1, tzinfo=timezone.utc)
        body = "body"
        htmlBody = "<p><img src='inline.png' alt='inline.png'></p>"

        def close(self):
            return None

    class _FakeExtractMsg:
        @staticmethod
        def Message(_path: str):
            return _FakeMessage()

    monkeypatch.setattr("offline_sources._import_extract_msg", lambda: _FakeExtractMsg())

    source = MsgFileSource(msg_path)
    mails = tuple(source.iter_all_mails())

    assert len(mails) == 1
    assert len(mails[0].attachments) == 1
    assert mails[0].attachments[0].content_location == "inline.png"
    assert mails[0].attachments[0].is_inline is True


def test_pst_source_rejects_non_pst_input(tmp_path: Path):
    source = PstFileSource(tmp_path / "sample.txt")
    with pytest.raises(ValueError):
        tuple(source.iter_all_mails())


def test_pst_source_raises_when_readpst_missing(monkeypatch, tmp_path: Path):
    pst_path = tmp_path / "sample.pst"
    pst_path.write_text("pst", encoding="utf-8")

    monkeypatch.setattr("offline_sources.shutil.which", lambda _name: None)

    source = PstFileSource(pst_path)
    with pytest.raises(RuntimeError, match="readpst"):
        tuple(source.iter_all_mails())


def test_pst_source_cleans_temp_dir_when_readpst_fails(monkeypatch, tmp_path: Path):
    pst_path = tmp_path / "sample.pst"
    pst_path.write_text("pst", encoding="utf-8")

    export_root = tmp_path / "pst-export"

    monkeypatch.setattr("offline_sources.shutil.which", lambda _name: "/usr/bin/readpst")
    monkeypatch.setattr("offline_sources.tempfile.mkdtemp", lambda prefix: str(export_root))

    def fake_run(command, check, stdout, stderr):
        raise RuntimeError("boom")

    monkeypatch.setattr("offline_sources.subprocess.run", fake_run)

    source = PstFileSource(pst_path)
    with pytest.raises(RuntimeError, match="boom"):
        tuple(source.iter_all_mails())
    assert not export_root.exists()


def test_pst_source_iterates_messages_without_eml_suffix(monkeypatch, tmp_path: Path):
    pst_path = tmp_path / "sample.pst"
    pst_path.write_text("pst", encoding="utf-8")

    export_root = tmp_path / "pst-export-no-ext"
    inbox_dir = export_root / "Inbox"
    inbox_dir.mkdir(parents=True)

    message_path = inbox_dir / "message"
    message_path.write_text(
        "\n".join(
            [
                "From: Sender <sender@example.com>",
                "To: to@example.com",
                "Subject: Subject",
                "Date: Wed, 01 Apr 2026 00:00:00 +0000",
                "",
                "body",
            ]
        ),
        encoding="utf-8",
    )

    monkeypatch.setattr("offline_sources.shutil.which", lambda _name: "/usr/bin/readpst")
    monkeypatch.setattr("offline_sources.tempfile.mkdtemp", lambda prefix: str(export_root))
    monkeypatch.setattr("offline_sources.subprocess.run", lambda *args, **kwargs: None)

    source = PstFileSource(pst_path)
    mails = tuple(source.iter_all_mails(folders=("Inbox",)))

    assert len(mails) == 1
    assert mails[0].subject == "Subject"
    assert mails[0].body_text.strip() == "body"


def test_pst_source_iterates_messages_and_saves_attachments(monkeypatch, tmp_path: Path):
    pst_path = tmp_path / "sample.pst"
    pst_path.write_text("pst", encoding="utf-8")

    export_root = tmp_path / "pst-export"
    inbox_dir = export_root / "Inbox"
    inbox_dir.mkdir(parents=True)

    eml_path = inbox_dir / "message.eml"
    eml_path.write_text(
        "\n".join(
            [
                "From: Sender <sender@example.com>",
                "To: to@example.com",
                "Cc: cc@example.com",
                "Subject: Subject",
                "Date: Wed, 01 Apr 2026 00:00:00 +0000",
                "Message-ID: <pst-1@example.com>",
                'Content-Type: multipart/mixed; boundary="BOUNDARY"',
                "",
                "--BOUNDARY",
                'Content-Type: text/plain; charset="utf-8"',
                "",
                "body",
                "--BOUNDARY",
                'Content-Type: text/html; charset="utf-8"',
                "",
                "<p>body</p>",
                "--BOUNDARY",
                "Content-Type: text/plain",
                'Content-Disposition: attachment; filename="doc.txt"',
                "",
                "hello",
                "--BOUNDARY--",
                "",
            ]
        ),
        encoding="utf-8",
    )

    monkeypatch.setattr("offline_sources.shutil.which", lambda _name: "/usr/bin/readpst")

    def fake_run(command, check, stdout, stderr):
        assert command[:2] == ["/usr/bin/readpst", "-D"]
        assert command[-1] == str(pst_path)
        return None

    monkeypatch.setattr("offline_sources.subprocess.run", fake_run)
    monkeypatch.setattr("offline_sources.tempfile.mkdtemp", lambda prefix: str(export_root))

    source = PstFileSource(pst_path)
    mails = tuple(source.iter_all_mails(folders=("Inbox",)))

    assert len(mails) == 1
    assert mails[0].subject == "Subject"
    assert mails[0].sender == "Sender <sender@example.com>"
    assert mails[0].recipients == ("to@example.com",)
    assert mails[0].cc_recipients == ("cc@example.com",)
    assert mails[0].body_text.strip() == "body"
    assert mails[0].body_html.strip() == "<p>body</p>"
    assert len(mails[0].attachments) == 1

    saved = source.save_attachments(mails[0].message_id, tmp_path / "attachments")
    assert len(saved) == 1
    assert saved[0].filename == "doc.txt"
    assert saved[0].path.read_text(encoding="utf-8") == "hello"


def test_pst_source_collects_inline_cid_attachment_parts(monkeypatch, tmp_path: Path):
    pst_path = tmp_path / "sample.pst"
    pst_path.write_text("pst", encoding="utf-8")

    export_root = tmp_path / "pst-export-inline"
    inbox_dir = export_root / "Inbox"
    inbox_dir.mkdir(parents=True)

    eml_path = inbox_dir / "message.eml"
    eml_path.write_text(
        "\n".join(
            [
                "From: Sender <sender@example.com>",
                "To: to@example.com",
                "Subject: Subject",
                "Date: Wed, 01 Apr 2026 00:00:00 +0000",
                "Message-ID: <pst-inline@example.com>",
                'Content-Type: multipart/related; boundary="BOUNDARY"',
                "",
                "--BOUNDARY",
                'Content-Type: text/html; charset="utf-8"',
                "",
                "<p>Before</p><img src=\"cid:image001\" alt=\"image\"><p>After</p>",
                "--BOUNDARY",
                "Content-Type: image/png",
                "Content-ID: <image001>",
                "Content-Disposition: inline",
                'Content-Transfer-Encoding: base64',
                'Content-Location: inline.png',
                "",
                "aGVsbG8=",
                "--BOUNDARY--",
                "",
            ]
        ),
        encoding="utf-8",
    )

    monkeypatch.setattr("offline_sources.shutil.which", lambda _name: "/usr/bin/readpst")
    monkeypatch.setattr("offline_sources.tempfile.mkdtemp", lambda prefix: str(export_root))
    monkeypatch.setattr("offline_sources.subprocess.run", lambda *args, **kwargs: None)

    source = PstFileSource(pst_path)
    mails = tuple(source.iter_all_mails(folders=("Inbox",)))

    assert len(mails) == 1
    assert len(mails[0].attachments) == 1
    assert mails[0].attachments[0].content_id == "<image001>"
    assert mails[0].attachments[0].content_location == "inline.png"
    assert mails[0].attachments[0].is_inline is True

    saved = source.save_attachments(mails[0].message_id, tmp_path / "attachments")
    assert len(saved) == 1
    assert saved[0].content_id == "<image001>"
    assert saved[0].content_location == "inline.png"
    assert saved[0].is_inline is True
