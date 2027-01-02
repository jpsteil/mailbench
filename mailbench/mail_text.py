"""Getting the readable text of emails."""

import html
import re
from html.parser import HTMLParser

from mailbench.quoted_text import find_text_quote, fold_quotes


class _TextExtractor(HTMLParser):
    """Gets the text of an email that a person would see."""

    _BLOCKS = {"p", "div", "br", "tr", "li", "table", "ul", "ol", "blockquote", "hr", "pre",
               "h1", "h2", "h3", "h4", "h5", "h6"}
    _SKIPPED = {"head", "style", "script", "title"}
    _VOID = {"area", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}
    _HIDDEN = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden|font-size\s*:\s*0(?![.\d]*[1-9])", re.IGNORECASE)

    def __init__(self, keep_hidden: bool):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.has_quote = False
        self._keep_hidden = keep_hidden
        self._skipping = ""  # The tag whose end is awaited
        self._depth = 0

    def handle_starttag(self, tag, attrs):
        if self._skipping:
            self._depth += tag == self._skipping
            return
        values = {name: value or "" for name, value in attrs}
        is_quote = tag == "details" and values.get("class") == "mailbench-quote"
        is_hidden = not self._keep_hidden and ("hidden" in values or self._HIDDEN.search(values.get("style", "")))
        if tag not in self._VOID and (is_quote or is_hidden or tag in self._SKIPPED):
            self.has_quote |= is_quote
            self._skipping, self._depth = tag, 1
            return
        if tag in self._BLOCKS:
            self.parts.append("\n")
        elif tag in ("td", "th"):
            self.parts.append(" ")
        if tag == "li":
            self.parts.append("- ")

    def handle_endtag(self, tag):
        if self._skipping:
            self._depth -= tag == self._skipping
            if not self._depth:
                self._skipping = ""
        elif tag in self._BLOCKS:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skipping:
            self.parts.append(re.sub(r"\s+", " ", data))


def _tidy(text: str) -> str:
    # Invisible characters fill up the previews of newsletters
    text = re.sub(r"[\u00ad\u034f\u061c\u200b-\u200f\u2060-\u2064\ufeff\U000e0000-\U000e007f]", "", text)
    text = re.sub(r"[^\S\n]+", " ", text)
    return re.sub(r"\n{3,}", "\n\n", re.sub(r" ?\n ?", "\n", text)).strip()


def body_to_text(body: str, is_html: bool, subject: str = "", with_quotes: bool = False) -> tuple[str, bool]:
    """Get the readable text of an email. Returns (text, whether earlier messages below it were left out)."""
    if not is_html:
        start = None
        if not with_quotes and not re.match(r"\s*(fwd?|wg|tr)\s*:", subject, re.IGNORECASE):
            start = find_text_quote(body.splitlines(keepends=True))
        return _tidy(body if start is None else body[:start]), start is not None
    source = body if with_quotes else fold_quotes(body, subject)
    for keep_hidden in (False, True):  # Rather show too much than nothing
        extractor = _TextExtractor(keep_hidden)
        extractor.feed(source)
        extractor.close()
        text = _tidy("".join(extractor.parts))
        if text:
            break
    return text, extractor.has_quote


def message_body(parts: list[dict]) -> tuple[str, bool]:
    """Join the parts of an email from the server. Returns (content, whether it's HTML)."""
    parts = parts or []
    kinds = [part.get("contentType") for part in parts]
    if kinds == ["ctTextPlain", "ctTextHtml"]:  # Also the same, in the order of the email itself
        parts = parts[1:]
    kept: list[dict] = []
    for part in parts:
        # A plain text right after HTML is the same again
        if not (part.get("contentType") == "ctTextPlain" and kept and kept[-1].get("contentType") == "ctTextHtml"):
            kept.append(part)
    if not any(part.get("contentType") == "ctTextHtml" for part in kept):
        return "\n\n".join(part.get("content") or "" for part in kept), False
    return "\n<br>\n".join(
        part.get("content") or "" if part.get("contentType") == "ctTextHtml"
        else html.escape(part.get("content") or "").replace("\n", "<br>") for part in kept), True
