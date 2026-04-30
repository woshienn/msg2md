from __future__ import annotations

import codecs
import hashlib
import re
import shutil
import subprocess
import tempfile
from contextlib import suppress
from dataclasses import dataclass
from datetime import datetime, timezone
from email import policy
from email.parser import BytesParser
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


def _find_readpst() -> str:
    readpst = shutil.which("readpst")
    if readpst:
        return readpst
    raise RuntimeError(
        "PST source requires readpst from libpst. Install libpst/readpst and try again."
    )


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
                    is_inline = bool(content_id or content_location)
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
    eml_path: Path
    part_index: int
    filename: str
    size_bytes: int
    content_id: str | None = None
    content_location: str | None = None
    is_inline: bool = False


class PstFileSource:
    def __init__(self, input_path: Path) -> None:
        self._input_path = input_path
        self._attachments: dict[str, tuple[_PstAttachmentRef, ...]] = {}
        self._export_root: Path | None = None

    def iter_all_mails(self, folders: Tuple[str, ...] | None = None) -> Iterator[MailLike]:
        if not self._input_path.is_file() or self._input_path.suffix.lower() != ".pst":
            raise ValueError("PST input must be a .pst file")

        self._cleanup_export_root()
        export_root = self._export_pst_to_eml_tree()
        self._export_root = export_root
        self._attachments = {}
        selected = tuple(_normalize_folder_path(folder) for folder in folders or () if folder.strip()) or None

        for eml_path in sorted(self._iter_pst_message_files(export_root)):
            folder_path = self._eml_folder_path(export_root, eml_path)
            if not _path_matches(selected, folder_path):
                continue
            message = BytesParser(policy=policy.default).parsebytes(eml_path.read_bytes())
            raw_id = message.get("Message-ID")
            fallback_seed = str(eml_path.relative_to(export_root))
            message_id = _stable_message_id(raw_id, fallback_seed=fallback_seed)
            refs: list[_PstAttachmentRef] = []
            attachment_metas: list[AttachmentMeta] = []
            for part_index, part in self._iter_eml_attachments(message):
                filename = _safe_name(part.get_filename() or "attachment.bin")
                data = part.get_payload(decode=True) or b""
                size_bytes = len(data)
                content_id = str(part.get("Content-ID") or "").strip() or None
                content_location = str(part.get("Content-Location") or "").strip() or None
                is_inline = str(part.get_content_disposition() or "").lower() == "inline" or bool(content_id)
                refs.append(
                    _PstAttachmentRef(
                        eml_path=eml_path,
                        part_index=part_index,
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
                subject=str(message.get("Subject") or ""),
                sender=str(message.get("From") or ""),
                recipients=_split_addresses(message.get("To")),
                sent_ts=_parse_ts(message.get("Date")),
                cc_recipients=_split_addresses(message.get("Cc")),
                attachments=tuple(attachment_metas),
                body_text=self._eml_body(message, prefer_html=False),
                body_html=self._eml_body(message, prefer_html=True),
            )

    def save_attachments(self, message_id: str, output_dir: Path) -> tuple[SavedAttachment, ...]:
        refs = self._attachments.get(message_id, ())
        if not refs:
            return ()

        output_dir.mkdir(parents=True, exist_ok=True)
        saved: list[SavedAttachment] = []
        used_names: set[str] = set()
        first_eml = refs[0].eml_path
        message = BytesParser(policy=policy.default).parsebytes(first_eml.read_bytes())
        parts = dict(self._iter_eml_attachments(message))
        for ref in refs:
            part = parts.get(ref.part_index)
            if part is None:
                continue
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
            target.write_bytes(part.get_payload(decode=True) or b"")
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

    def _export_pst_to_eml_tree(self) -> Path:
        readpst = _find_readpst()
        export_root = Path(tempfile.mkdtemp(prefix="msg2md-pst-"))
        try:
            subprocess.run(
                [readpst, "-D", "-M", "-o", str(export_root), str(self._input_path)],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
            )
        except Exception:
            shutil.rmtree(export_root, ignore_errors=True)
            raise
        return export_root

    def _cleanup_export_root(self) -> None:
        export_root = self._export_root
        self._export_root = None
        if export_root is None:
            return
        with suppress(FileNotFoundError):
            shutil.rmtree(export_root)

    def _eml_folder_path(self, export_root: Path, eml_path: Path) -> str:
        rel_parent = eml_path.parent.relative_to(export_root)
        return "/".join(part for part in rel_parent.parts if part)

    def _iter_pst_message_files(self, export_root: Path) -> Iterator[Path]:
        for path in sorted(export_root.rglob("*")):
            if not path.is_file():
                continue
            if path.suffix.lower() in {".eml", ".msg"}:
                yield path
                continue
            if path.suffix:
                continue
            if self._looks_like_rfc822_message(path):
                yield path

    def _looks_like_rfc822_message(self, path: Path) -> bool:
        try:
            head = path.read_bytes()[:2048]
        except OSError:
            return False
        return any(
            marker in head
            for marker in (
                b"From:",
                b"Subject:",
                b"Date:",
                b"Message-ID:",
                b"Content-Type:",
            )
        )

    def _iter_eml_attachments(self, message: Any) -> Iterator[tuple[int, Any]]:
        for part_index, part in enumerate(message.walk()):
            if part.is_multipart():
                continue
            disposition = str(part.get_content_disposition() or "").lower()
            has_inline_reference = bool(part.get("Content-ID") or part.get("Content-Location"))
            if part.get_filename() or disposition in {"attachment", "inline"} or has_inline_reference:
                yield part_index, part

    def _eml_body(self, message: Any, *, prefer_html: bool) -> str:
        preferred = "html" if prefer_html else "plain"
        alternative = "plain" if prefer_html else "html"
        for content_subtype in (preferred, alternative):
            part = message.get_body(preferencelist=(content_subtype,))
            if part is None:
                continue
            payload = part.get_content()
            if isinstance(payload, str):
                return payload
        if message.get_content_maintype() == "text":
            payload = message.get_content()
            if isinstance(payload, str):
                return payload
        return ""
