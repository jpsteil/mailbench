"""Folding of the older messages quoted below an email."""

import html
import re
from html.parser import HTMLParser
from typing import Optional

_VOID = {"area", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}
_MAX_SIZE = 1_500_000  # Reading larger ones would be noticeable

_ORIGINAL_MESSAGE = re.compile(r"^\s*-{2,}\s*Original Message\s*-{2,}\s*$", re.IGNORECASE)
_WROTE = re.compile(r"^\s*(On\b.*\bwrote:|.*\bwrote:)\s*$")
_FORWARDED = re.compile(r"\s*(-{2,}\s*Forwarded message|Begin forwarded message)", re.IGNORECASE)

FOLD_STYLE = """
    details.mailbench-quote > summary {
        display: inline-block; list-style: none; cursor: pointer; user-select: none;
        margin: 10px 0; padding: 0 9px 4px; border-radius: 9px;
        background: #e8eaed; color: #5f6368; font: bold 14px/14px sans-serif; letter-spacing: 1px;
    }
    details.mailbench-quote > summary::-webkit-details-marker { display: none; }
    details.mailbench-quote > summary:hover { background: #d5d8dc; }
"""
_OPEN = '<details class="mailbench-quote"><summary title="Show or hide the earlier messages">...</summary>'
_CLOSE = "</details>"


class _Element:
    def __init__(self, tag: str, start: int, parent: Optional["_Element"], seen: int):
        self.tag = tag
        self.start = start
        self.end = 0
        self.parent = parent
        self.seen = seen  # Visible characters before it
        self.seen_after = 0


class _QuoteFinder(HTMLParser):
    """Finds the elements that start a quoted message."""

    def __init__(self, source: str):
        super().__init__(convert_charrefs=True)
        self._source = source
        self._line_starts = [0] + [m.end() for m in re.finditer("\n", source)]
        self._seen = 0  # Visible characters so far. An image counts too.
        self.texts: list[tuple[int, str]] = []
        self.root = _Element("", 0, None, 0)
        self._current = self.root
        self.quotes: list[tuple[_Element, bool]] = []  # element, whether only it is the quote
        self.feed(source)
        self.close()
        while self._current:
            self._finish(len(source))

    def _offset(self) -> int:
        line, column = self.getpos()
        return self._line_starts[line - 1] + column

    def _finish(self, end: int):
        self._current.end = end
        self._current.seen_after = self._seen
        self._current = self._current.parent

    def handle_starttag(self, tag, attrs):
        if tag == "img":
            self._seen += 1
        attrs = {name: value or "" for name, value in attrs}
        element = _Element(tag, self._offset(), self._current, self._seen)
        only_element = self._is_quote(tag, attrs)
        if only_element is not None:
            self.quotes.append((element, only_element))
        if tag not in _VOID:
            self._current = element

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)  # Browsers ignore the slash

    def handle_endtag(self, tag):
        element = self._current
        while element.parent and element.tag != tag:
            element = element.parent
        if not element.parent:
            return  # Never opened
        while self._current is not element:
            self._finish(self._offset())
        self._finish(self._tag_end())

    def _tag_end(self) -> int:
        """Get the end of the current closing tag."""
        end = self._source.find(">", self._offset())
        return end + 1 if end >= 0 else len(self._source)

    def handle_data(self, data):
        if self._current.tag in ("title", "style", "script"):
            return
        visible = re.sub(r"[\s\u200b\u200c\ufeff]+", "", data)
        if visible:
            self.texts.append((self._seen, data))
            self._seen += len(visible)

    @staticmethod
    def _is_quote(tag: str, attrs: dict) -> Optional[bool]:
        """Check for a quote: True if it's just this element, False if all that follows belongs to it."""
        ident = attrs.get("id", "").lower()
        classes = attrs.get("class", "").lower()
        style = re.sub(r"\s", "", attrs.get("style", "").lower())
        if tag == "blockquote":
            return True if attrs.get("type", "").lower() == "cite" or "quote" in classes else None
        if tag == "div":
            if "gmail_quote" in classes or "yahoo_quoted" in classes:
                return True
            if ident.endswith(("divrplyfwdmsg", "appendonsend")):
                return False
            # Outlook's line above the headers of the original message
            if re.search(r"border:none;border-top:solid#[0-9a-f]{6}1\.0pt", style):
                return False
        if tag == "td" and re.search(r"background-color:(#ccc|rgb\(204,204,204\));width:3px", style):
            return True  # The line beside quotes in replies from Mailbench
        return None


def fold_quotes(source: str, subject: str = "") -> str:
    """Put the older messages at the end of an HTML email behind a button.

    Leaves the email alone if anything was written below or between the
    quotes, if there is nothing above them, or if it's a forwarded message.
    """
    if len(source) > _MAX_SIZE or re.match(r"\s*(fwd?|wg|tr)\s*:", subject, re.IGNORECASE):
        return source
    # Outlook's conditional comments would confuse the parser. Blanking them keeps the positions.
    finder = _QuoteFinder(re.sub(r"<!--.*?-->|<![^>]*>", lambda m: " " * len(m.group()), source,
                                 flags=re.DOTALL))
    total = finder.root.seen_after
    for element, only_element in finder.quotes:
        if element.seen == 0:
            return source  # Nothing above it
        # The quote can be inside elements that hold nothing else before it
        while element.parent and element.parent.parent and element.parent.seen == element.seen:
            element = element.parent
        parent = element.parent
        last = element if only_element else parent
        if last.seen_after != total and last is not finder.root:
            continue  # Something follows
        if element.seen == total:
            continue  # Nothing in it
        quoted = "".join(text for seen, text in finder.texts if seen >= element.seen)
        if _FORWARDED.match(quoted):
            return source
        end = finder.root.end if parent is finder.root else _content_end(source, parent)
        return source[:element.start] + _OPEN + source[element.start:end] + _CLOSE + source[end:]
    return source


def _content_end(source: str, element: _Element) -> int:
    """Get where the content of an element ends, before its closing tag."""
    start = source.rfind("</", element.start, element.end)
    is_closed = start >= 0 and re.fullmatch(rf"</{element.tag}\s*>", source[start:element.end], re.IGNORECASE)
    return start if is_closed else element.end


def text_to_html(text: str, subject: str = "") -> str:
    """Convert a plain text email to HTML, with the quoted messages at its end folded."""
    def escape(part):
        return html.escape(part, quote=False).replace("\n", "<br>")

    start = _find_text_quote(text.splitlines(keepends=True))
    if start is None or re.match(r"\s*(fwd?|wg|tr)\s*:", subject, re.IGNORECASE):
        return escape(text)
    return escape(text[:start]) + _OPEN + escape(text[start:]) + _CLOSE


def _find_text_quote(lines: list[str]) -> Optional[int]:
    """Get the position where the quoted messages at the end of a text start."""
    first = next((i for i, line in enumerate(lines) if _ORIGINAL_MESSAGE.match(line)), None)
    if first is None:
        first = len(lines)
        while first and (not lines[first - 1].strip() or lines[first - 1].startswith(">")):
            first -= 1
        if not any(line.startswith(">") for line in lines[first:]):
            return None
        # Also the line above it, or two if it was wrapped
        if first and _WROTE.match(lines[first - 1]):
            first -= 1
        elif first > 1 and lines[first - 2].startswith("On ") and _WROTE.match(
                lines[first - 2].rstrip() + " " + lines[first - 1]):
            first -= 2
    if not "".join(lines[:first]).strip():
        return None
    return sum(map(len, lines[:first]))
