from __future__ import annotations

from html import unescape
from html.parser import HTMLParser
import re
from urllib.parse import quote


_OUTLOOK_SEPARATOR_DIV_RE = re.compile(
    r"<div\b[^>]*\bstyle\s*=\s*(['\"])(?P<style>.*?)\1",
    re.IGNORECASE | re.DOTALL,
)
_OUTLOOK_MOBILE_REPLY_BLOCK_RE = re.compile(
    r"<div\b[^>]*\bid\s*=\s*(['\"])divRplyFwdMsg\1",
    re.IGNORECASE,
)
_OUTLOOK_MOBILE_REPLY_HR_RE = re.compile(r"<hr\b", re.IGNORECASE)


def _is_outlook_separator_style(style: str) -> bool:
    lowered_style = style.lower()
    return "border-top" in lowered_style and ("solid" in lowered_style or "#e1e1e1" in lowered_style)


def has_outlook_reply_separator(html: str) -> bool:
    for matched in _OUTLOOK_SEPARATOR_DIV_RE.finditer(html):
        if _is_outlook_separator_style(matched.group("style")):
            return True
    return bool(_OUTLOOK_MOBILE_REPLY_BLOCK_RE.search(html) and _OUTLOOK_MOBILE_REPLY_HR_RE.search(html))


def _encode_markdown_link_path(path: str) -> str:
    if path.lower().startswith(("http://", "https://")):
        return quote(path, safe=":/-_.~?&=#%")
    return quote(path, safe=":/-_.~")


def _normalize_image_source(value: str) -> str:
    normalized = value.strip().strip("<>").strip()
    if normalized.lower().startswith("cid:"):
        normalized = normalized[4:]
    return normalized.strip().lower()


def _normalize_image_alt(value: str) -> str:
    normalized = value.strip().lower()
    if not normalized:
        return ""
    return normalized.removesuffix(".png").removesuffix(".jpg").removesuffix(".jpeg").removesuffix(".gif").removesuffix(".bmp").removesuffix(".webp")


def _normalize_attachment_display_name(value: str) -> str:
    normalized = value.strip().lower()
    if not normalized:
        return ""
    normalized = normalized.removesuffix(".png").removesuffix(".jpg").removesuffix(".jpeg").removesuffix(".gif").removesuffix(".bmp").removesuffix(".webp")
    normalized = re.sub(r"(?:_\d+)+$", "", normalized)
    return normalized


def _escape_markdown_image_alt(text: str) -> str:
    return text.replace("\\", "\\\\").replace("]", "\\]").replace("[", "\\[")


class _SimpleHtmlToMarkdownParser(HTMLParser):
    def __init__(self, image_links_by_source: dict[str, str] | None = None) -> None:
        super().__init__()
        self._parts: list[str] = []
        self._current_link: str | None = None
        self._current_link_text: list[str] = []
        self._image_links_by_source = image_links_by_source or {}
        self._image_links_by_alt = self._build_alt_lookup(self._image_links_by_source)

        self._in_table = False
        self._table_rows: list[list[str]] = []
        self._current_row: list[str] | None = None
        self._current_cell: list[str] | None = None

        self._ignored_tag_depth = 0
        self._in_outlook_separator_div = False
        self._in_outlook_mobile_reply_div = False

    def _append_text(self, value: str) -> None:
        if self._current_cell is not None:
            self._current_cell.append(value)
            return
        if self._current_link is not None:
            self._current_link_text.append(value)
            return
        self._parts.append(value)

    def _ensure_blank_line(self) -> None:
        if not self._parts:
            return
        if self._parts[-1].endswith("\n\n"):
            return
        if self._parts[-1].endswith("\n"):
            self._parts[-1] += "\n"
            return
        self._parts.append("\n\n")

    def _flush_link(self) -> None:
        if self._current_link is None:
            return
        text = "".join(self._current_link_text).strip()
        current_link = self._current_link
        self._current_link = None
        self._current_link_text = []
        if text and current_link:
            self._append_text(f"[{text}]({_encode_markdown_link_path(current_link)})")
        elif text:
            self._append_text(text)

    def _build_alt_lookup(self, image_links_by_source: dict[str, str]) -> dict[str, str]:
        lookup: dict[str, str] = {}
        for key, path in image_links_by_source.items():
            filename = path.rsplit("/", 1)[-1]
            stem = filename.rsplit(".", 1)[0]
            stem = stem.rsplit("_", 1)[0]
            normalized = _normalize_attachment_display_name(stem)
            if normalized and normalized not in lookup:
                lookup[normalized] = path
        return lookup

    def _append_image(self, src: str, alt: str) -> None:
        normalized_alt = _escape_markdown_image_alt(alt.strip() or "image")
        normalized_src = _normalize_image_source(src)
        link = self._image_links_by_source.get(normalized_src)
        if link:
            self._append_text(f"![{normalized_alt}]({_encode_markdown_link_path(link)})")
            return
        alt_link = self._image_links_by_alt.get(_normalize_image_alt(alt))
        if alt_link:
            self._append_text(f"![{normalized_alt}]({_encode_markdown_link_path(alt_link)})")
            return
        if src.lower().startswith(("http://", "https://")):
            self._append_text(f"![{normalized_alt}]({_encode_markdown_link_path(src)})")
            return
        self._append_text(f"[inline image: {alt.strip() or 'image'}]")

    def handle_starttag(self, tag: str, attrs) -> None:
        lowered = tag.lower()

        if lowered in ("script", "style", "head"):
            self._ignored_tag_depth += 1
            return
        if self._ignored_tag_depth > 0:
            return

        if lowered == "div":
            style = ""
            div_id = ""
            for key, value in attrs:
                lowered_key = key.lower()
                if lowered_key == "style" and value:
                    style = value
                if lowered_key == "id" and value:
                    div_id = value
            if _is_outlook_separator_style(style):
                self._ensure_blank_line()
                self._parts.append("-----Original Message-----\n")
                self._in_outlook_separator_div = True
                return
            if div_id.lower() == "divrplyfwdmsg":
                if not self._parts or self._parts[-1] != "-----Original Message-----\n":
                    self._ensure_blank_line()
                    self._parts.append("-----Original Message-----\n")
                self._in_outlook_mobile_reply_div = True
            return

        if lowered == "table":
            self._in_table = True
            self._table_rows = []
            self._current_row = None
            self._current_cell = None
            return

        if self._in_table and lowered == "tr":
            self._current_row = []
            return

        if self._in_table and lowered in ("th", "td"):
            self._current_cell = []
            return

        if lowered == "br":
            self._append_text("\n")
            return

        if lowered == "p":
            if self._parts and not self._parts[-1].endswith("\n"):
                self._parts.append("\n")
            return

        if lowered == "a":
            href = ""
            for key, value in attrs:
                if key.lower() == "href" and value:
                    href = value
                    break
            self._current_link = href
            self._current_link_text = []
            return

        if lowered == "img":
            src = ""
            alt = ""
            for key, value in attrs:
                lowered_key = key.lower()
                if lowered_key == "src" and value:
                    src = value
                elif lowered_key == "alt" and value:
                    alt = value
            if src:
                self._append_image(src, alt)

    def handle_endtag(self, tag: str) -> None:
        lowered = tag.lower()

        if lowered in ("script", "style", "head"):
            if self._ignored_tag_depth > 0:
                self._ignored_tag_depth -= 1
            return
        if self._ignored_tag_depth > 0:
            return

        if lowered == "div":
            if self._in_outlook_mobile_reply_div:
                self._in_outlook_mobile_reply_div = False
                return
            if self._in_outlook_separator_div:
                self._in_outlook_separator_div = False
            return

        if lowered == "p":
            self._parts.append("\n")
            return

        if lowered == "a":
            self._flush_link()
            return

        if self._in_table and lowered in ("th", "td"):
            if self._current_cell is None or self._current_row is None:
                return
            raw_text = "".join(self._current_cell)
            compact = " ".join(unescape(raw_text).split())
            escaped = compact.replace("|", "\\|")
            self._current_row.append(escaped)
            self._current_cell = None
            return

        if self._in_table and lowered == "tr":
            if self._current_row:
                self._table_rows.append(self._current_row)
            self._current_row = None
            return

        if self._in_table and lowered == "table":
            self._in_table = False
            rendered = self._render_table()
            if rendered:
                if self._parts and not self._parts[-1].endswith("\n"):
                    self._parts.append("\n")
                self._parts.append(rendered)
                self._parts.append("\n")
            self._table_rows = []
            self._current_row = None
            self._current_cell = None

    def handle_data(self, data: str) -> None:
        if self._ignored_tag_depth > 0:
            return

        text = unescape(data)
        if not text:
            return

        if self._current_link is not None:
            self._current_link_text.append(text)
            return

        self._append_text(text)

    def _render_table(self) -> str:
        if not self._table_rows:
            return ""

        col_count = max(len(row) for row in self._table_rows)
        normalized = tuple(
            tuple([*row, *([""] * (col_count - len(row)))])
            for row in self._table_rows
        )

        header = normalized[0]
        body = normalized[1:]
        divider = tuple("---" for _ in range(col_count))

        lines = [
            "| " + " | ".join(header) + " |",
            "| " + " | ".join(divider) + " |",
            *["| " + " | ".join(row) + " |" for row in body],
        ]
        return "\n".join(lines)

    def result(self) -> str:
        self._flush_link()
        joined = "".join(self._parts)
        stripped_lines = [line.strip() for line in joined.splitlines()]

        compacted: list[str] = []
        previous_blank = True
        for line in stripped_lines:
            if not line:
                if not previous_blank:
                    compacted.append("")
                previous_blank = True
                continue
            compacted.append(line)
            previous_blank = False

        return "\n".join(compacted).strip()


def html_to_markdown(html: str, image_links_by_source: dict[str, str] | None = None) -> str:
    parser = _SimpleHtmlToMarkdownParser(image_links_by_source=image_links_by_source)
    parser.feed(html)
    parser.close()
    return parser.result()
