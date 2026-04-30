from __future__ import annotations

import codecs
import hashlib
import re
from dataclasses import dataclass
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any, Iterator, Sequence, Tuple

from outlook_client import SavedAttachment
from subject_grouper import AttachmentMeta, MailLike


def _import_extract_msg() -> Any:
    try:
        import extract_msg  # type: ignore
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("MSG source requires extract-msg: pip install extract-msg") from exc
    return extract_msg


def _import_pypff() -> Any:
    try:
        import pypff  # type: ignore
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("PST source requires pypff: pip install pypff") from exc
    return pypff


def _split_addresses(raw: str | None) -> Tuple[str, ...]:
    text = str(raw or "").strip()
    if not text:
        return ()
    normalized = text.replace(";", ",")
    return tuple(part.strip() for part in normalized.split(",") if part.strip())


def _parse_ts(raw: Any) -> int:
    if raw is None:
        return 0
    if isinstance(raw, datetime):
        dt = raw
    else:
        parsed = parsedate_to_datetime(str(raw))
        if parsed is None:
            return 0
        dt = parsed
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return int(dt.timestamp())


def _safe_name(name: str) -> str:
    cleaned = "".join("_" if ch in '<>:"/\\|?*\n\r\t' else ch for ch in Path(name).name)
    compact = " ".join(cleaned.split())
    return compact or "attachment.bin"


def _stable_message_id(raw: str | None, fallback_seed: str) -> str:
    candidate = (raw or "").strip()
    if candidate:
        return candidate
    digest = hashlib.sha1(fallback_seed.encode("utf-8")).hexdigest()[:16]
    return f"offline-{digest}"


def _folder_name(folder: Any) -> str:
    return str(getattr(folder, "name", "") or getattr(folder, "identifier", "") or "").strip()


def _normalize_folder_path(value: str) -> str:
    parts = [part.strip().lower() for part in value.replace("\\", "/").split("/") if part.strip()]
    return "/".join(parts)


def _path_matches(selected: tuple[str, ...] | None, current_path: str) -> bool:
    if selected is None:
        return True
    normalized = _normalize_folder_path(current_path)
    for candidate in selected:
        if normalized == candidate or normalized.endswith(f"/{candidate}"):
            return True
    return False


def _coerce_bytes(value: Any) -> bytes:
    if isinstance(value, bytes):
        return value
    if isinstance(value, bytearray):
        return bytes(value)
    if isinstance(value, memoryview):
        return value.tobytes()
    if value is None:
        return b""
    return bytes(value)


_ESCAPED_BYTE_RUN_RE = re.compile(r"(?:\\x[0-9a-fA-F]{2}){2,}")


def _decode_msg_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return _unescape_if_escaped_text(value)

    raw = _coerce_bytes(value)
    if not raw:
        return ""

    for encoding in ("utf-8", "gb18030", "big5", "latin-1"):
        try:
            return _unescape_if_escaped_text(raw.decode(encoding))
        except UnicodeDecodeError:
            continue

    return _unescape_if_escaped_text(raw.decode("utf-8", errors="replace"))


def _unescape_if_escaped_text(text: str) -> str:
    if "\\x" not in text:
        return text

    def decode_match(match: re.Match[str]) -> str:
        try:
            escaped = codecs.decode(match.group(0), "unicode_escape")
            raw = escaped.encode("latin-1")
        except (UnicodeDecodeError, UnicodeEncodeError):
            return match.group(0)

        for encoding in ("utf-8", "gb18030", "big5", "latin-1"):
            try:
                return raw.decode(encoding)
            except UnicodeDecodeError:
                continue
        return match.group(0)

    return _ESCAPED_BYTE_RUN_RE.sub(decode_match, text)


def _is_msg_file(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() == ".msg"


@dataclass(frozen=True)
class _MsgAttachmentRef:
    msg_path: Path
    index: int
    filename: str
    size_bytes: int
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


class MsgFileSource:
    def __init__(self, input_path: Path) -> None:
        self._input_path = input_path
        self._attachments: dict[str, tuple[_MsgAttachmentRef, ...]] = {}

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        del folders
        extract_msg = _import_extract_msg()
        self._attachments = {}
        for msg_path in self._iter_msg_files():
            message = extract_msg.Message(str(msg_path))
            try:
                raw_id = getattr(message, "message_id", None)
                message_id = _stable_message_id(raw_id, fallback_seed=str(msg_path.resolve()))
                refs: list[_MsgAttachmentRef] = []
                attachment_metas: list[AttachmentMeta] = []
                attachments = tuple(getattr(message, "attachments", ()) or ())
                for index, attachment in enumerate(attachments):
                    filename = _safe_name(
                        str(
                            getattr(attachment, "longFilename", None)
                            or getattr(attachment, "filename", None)
                            or "attachment.bin"
                        )
                    )
                    data = getattr(attachment, "data", b"")
                    size_bytes = len(data) if isinstance(data, (bytes, bytearray)) else 0
                    content_id = getattr(attachment, "cid", None)
                    content_location = getattr(attachment, "contentLocation", None)
                    is_inline = bool(content_id)
                    refs.append(
                        _MsgAttachmentRef(
                            msg_path=msg_path,
                            index=index,
                            filename=filename,
                            size_bytes=size_bytes,
                            content_id=content_id,
                            content_location=content_location,
                            is_inline=is_inline,
                        )
                    )
                    attachment_metas.append(
                        AttachmentMeta(
                            filename=filename,
                            size_bytes=size_bytes,
                            content_id=content_id,
                            content_location=content_location,
                            is_inline=is_inline,
                        )
                    )
                self._attachments[message_id] = tuple(refs)
                yield MailLike(
                    message_id=message_id,
                    subject=str(getattr(message, "subject", "") or ""),
                    sender=str(getattr(message, "sender", "") or ""),
                    recipients=_split_addresses(getattr(message, "to", "")),
                    sent_ts=_parse_ts(getattr(message, "date", None)),
                    cc_recipients=_split_addresses(getattr(message, "cc", "")),
                    attachments=tuple(attachment_metas),
                    body_text=_decode_msg_text(getattr(message, "body", "")),
                    body_html=_decode_msg_text(getattr(message, "htmlBody", "")),
                )
            finally:
                close = getattr(message, "close", None)
                if callable(close):
                    close()

    def save_attachments(self, message_id: str, output_dir: Path) -> tuple[SavedAttachment, ...]:
        refs = self._attachments.get(message_id, ())
        if not refs:
            return ()

        extract_msg = _import_extract_msg()
        first = refs[0]
        message = extract_msg.Message(str(first.msg_path))
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            attachments = tuple(getattr(message, "attachments", ()) or ())
            saved: list[SavedAttachment] = []
            used_names: set[str] = set()
            for ref in refs:
                if ref.index >= len(attachments):
                    continue
                attachment = attachments[ref.index]
                name = ref.filename
                if name in used_names:
                    stem = Path(name).stem
                    suffix = Path(name).suffix
                    counter = 2
                    while f"{stem}_{counter}{suffix}" in used_names:
                        counter += 1
                    name = f"{stem}_{counter}{suffix}"
                used_names.add(name)

                target = output_dir / name
                data = getattr(attachment, "data", b"")
                if isinstance(data, str):
                    target.write_text(data, encoding="utf-8")
                else:
                    target.write_bytes(bytes(data or b""))

                saved.append(
                    SavedAttachment(
                        filename=name,
                        path=target,
                        content_id=ref.content_id,
                        content_location=ref.content_location,
                        is_inline=ref.is_inline,
                    )
                )
            return tuple(saved)
        finally:
            close = getattr(message, "close", None)
            if callable(close):
                close()

    def _iter_msg_files(self) -> Iterator[Path]:
        if _is_msg_file(self._input_path):
            yield self._input_path
            return
        if self._input_path.is_dir():
            yield from sorted(path for path in self._input_path.rglob("*.msg") if path.is_file())
            return
        raise ValueError("MSG input must be a .msg file or a directory containing .msg files")


@dataclass(frozen=True)
class _PstAttachmentRef:
    folder_path: str
    message_index: int
    attachment_index: int
    filename: str
    size_bytes: int
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


class PstFileSource:
    def __init__(self, input_path: Path) -> None:
        self._input_path = input_path
        self._attachments: dict[str, tuple[_PstAttachmentRef, ...]] = {}

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        if not self._input_path.is_file() or self._input_path.suffix.lower() != ".pst":
            raise ValueError("PST input must be a .pst file")
        pypff = _import_pypff()
        self._attachments = {}
        selected = tuple(_normalize_folder_path(folder) for folder in folders or () if folder.strip()) or None

        pst = pypff.file()
        pst.open(str(self._input_path))
        try:
            root = pst.get_root_folder()
            for folder_path, folder in self._iter_pst_folders(root, parent_path=""):
                if not _path_matches(selected, folder_path):
                    continue
                for message_index, message in enumerate(self._iter_folder_messages(folder)):
                    raw_id = getattr(message, "transport_headers_message_id", None)
                    fallback_seed = f"{folder_path}:{message_index}:{getattr(message, 'subject', '')}"
                    message_id = _stable_message_id(raw_id, fallback_seed=fallback_seed)
                    refs: list[_PstAttachmentRef] = []
                    attachment_metas: list[AttachmentMeta] = []
                    attachments = tuple(self._iter_message_attachments(message))
                    for attachment_index, attachment in enumerate(attachments):
                        filename = _safe_name(
                            str(
                                getattr(attachment, "get_filename", lambda: None)()
                                or getattr(attachment, "identifier", None)
                                or "attachment.bin"
                            )
                        )
                        data = self._attachment_data(attachment)
                        size_bytes = len(data)
                        refs.append(
                            _PstAttachmentRef(
                                folder_path=folder_path,
                                message_index=message_index,
                                attachment_index=attachment_index,
                                filename=filename,
                                size_bytes=size_bytes,
                            )
                        )
                        attachment_metas.append(
                            AttachmentMeta(
                                filename=filename,
                                size_bytes=size_bytes,
                            )
                        )
                    self._attachments[message_id] = tuple(refs)
                    yield MailLike(
                        message_id=message_id,
                        subject=str(getattr(message, "subject", "") or ""),
                        sender=str(getattr(message, "sender_name", "") or getattr(message, "sender_email_address", "") or ""),
                        recipients=self._pst_recipients(message),
                        sent_ts=_parse_ts(getattr(message, "delivery_time", None)),
                        cc_recipients=self._pst_cc_recipients(message),
                        attachments=tuple(attachment_metas),
                        body_text=str(getattr(message, "plain_text_body", "") or ""),
                        body_html=str(getattr(message, "html_body", "") or ""),
                    )
        finally:
            pst.close()

    def save_attachments(self, message_id: str, output_dir: Path) -> tuple[SavedAttachment, ...]:
        refs = self._attachments.get(message_id, ())
        if not refs:
            return ()

        pypff = _import_pypff()
        pst = pypff.file()
        pst.open(str(self._input_path))
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            saved: list[SavedAttachment] = []
            used_names: set[str] = set()
            root = pst.get_root_folder()
            folder_map = dict(self._iter_pst_folders(root, parent_path=""))
            for ref in refs:
                folder = folder_map.get(ref.folder_path)
                if folder is None:
                    continue
                messages = tuple(self._iter_folder_messages(folder))
                if ref.message_index >= len(messages):
                    continue
                message = messages[ref.message_index]
                attachments = tuple(self._iter_message_attachments(message))
                if ref.attachment_index >= len(attachments):
                    continue
                attachment = attachments[ref.attachment_index]
                name = ref.filename
                if name in used_names:
                    stem = Path(name).stem
                    suffix = Path(name).suffix
                    counter = 2
                    while f"{stem}_{counter}{suffix}" in used_names:
                        counter += 1
                    name = f"{stem}_{counter}{suffix}"
                used_names.add(name)
                target = output_dir / name
                target.write_bytes(self._attachment_data(attachment))
                saved.append(SavedAttachment(filename=name, path=target))
            return tuple(saved)
        finally:
            pst.close()

    def _iter_pst_folders(self, folder: Any, *, parent_path: str) -> Iterator[tuple[str, Any]]:
        name = _folder_name(folder)
        current_path = "/".join(part for part in (parent_path, name) if part)
        if current_path:
            yield current_path, folder
        for child in self._iter_child_folders(folder):
            yield from self._iter_pst_folders(child, parent_path=current_path)

    def _iter_child_folders(self, folder: Any) -> Iterator[Any]:
        count = int(getattr(folder, "number_of_sub_folders", 0) or 0)
        if count > 0 and hasattr(folder, "get_sub_folder"):
            for index in range(count):
                yield folder.get_sub_folder(index)
            return
        sub_folders = getattr(folder, "sub_folders", None)
        if sub_folders is not None:
            for child in sub_folders:
                yield child

    def _iter_folder_messages(self, folder: Any) -> Iterator[Any]:
        count = int(getattr(folder, "number_of_sub_messages", 0) or 0)
        if count > 0 and hasattr(folder, "get_sub_message"):
            for index in range(count):
                yield folder.get_sub_message(index)
            return
        messages = getattr(folder, "sub_messages", None)
        if messages is not None:
            for message in messages:
                yield message

    def _iter_message_attachments(self, message: Any) -> Iterator[Any]:
        count = int(getattr(message, "number_of_attachments", 0) or 0)
        if count > 0 and hasattr(message, "get_attachment"):
            for index in range(count):
                yield message.get_attachment(index)
            return
        attachments = getattr(message, "attachments", None)
        if attachments is not None:
            for attachment in attachments:
                yield attachment

    def _attachment_data(self, attachment: Any) -> bytes:
        for attr in ("read_buffer", "data"):
            value = getattr(attachment, attr, None)
            if callable(value):
                return _coerce_bytes(value())
            if value is not None:
                return _coerce_bytes(value)
        return b""

    def _pst_recipients(self, message: Any) -> Tuple[str, ...]:
        display = getattr(message, "display_to", None)
        if display:
            return _split_addresses(str(display))
        return ()

    def _pst_cc_recipients(self, message: Any) -> Tuple[str, ...]:
        display = getattr(message, "display_cc", None)
        if display:
            return _split_addresses(str(display))
        return ()
