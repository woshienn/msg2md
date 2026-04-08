from __future__ import annotations

from html import unescape
from html.parser import HTMLParser


class _SimpleHtmlToMarkdownParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self._parts: list[str] = []
        self._current_link: str | None = None
        self._current_link_text: list[str] = []

    def handle_starttag(self, tag: str, attrs) -> None:
        lowered = tag.lower()
        if lowered == "br":
            self._parts.append("\n")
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

    def handle_endtag(self, tag: str) -> None:
        lowered = tag.lower()
        if lowered == "p":
            self._parts.append("\n")
            return
        if lowered == "a":
            if self._current_link is None:
                return
            text = "".join(self._current_link_text).strip()
            if text and self._current_link:
                self._parts.append(f"[{text}]({self._current_link})")
            elif text:
                self._parts.append(text)
            self._current_link = None
            self._current_link_text = []

    def handle_data(self, data: str) -> None:
        text = unescape(data)
        if not text:
            return
        if self._current_link is not None:
            self._current_link_text.append(text)
            return
        self._parts.append(text)

    def result(self) -> str:
        joined = "".join(self._parts)
        compact_lines = [line.strip() for line in joined.splitlines()]
        non_empty = [line for line in compact_lines if line]
        return "\n\n".join(non_empty)


def html_to_markdown(html: str) -> str:
    parser = _SimpleHtmlToMarkdownParser()
    parser.feed(html)
    parser.close()
    return parser.result()
