"""Cleaning of HTML from received emails before it is displayed or quoted."""

import html as html_module
import re

_MAX_PASSES = 20


# Light backgrounds, which name_papers() gives names: from white to light gray, by their darkest part
PAPER_LIMITS = (250, 244, 236, 228, 220)
_NAMED_PAPERS = {"white": "#ffffff", "snow": "#fffafa", "ghostwhite": "#f8f8ff", "whitesmoke": "#f5f5f5",
                 "gainsboro": "#dcdcdc"}
_STYLE = re.compile(r"""(\sstyle\s*=\s*)("[^"]*"|'[^']*')""", re.IGNORECASE)
_BACKGROUND = re.compile(
    r"""(\bbackground(?:-color)?\s*:[^;"'<>(]*?)(\#[0-9a-f]{6}\b|\#[0-9a-f]{3}\b|rgb\([\d\s,]+\)|\b[a-z]*white[a-z]*\b"""
    r"""|\bsnow\b|\bgainsboro\b)""", re.IGNORECASE)
_BGCOLOR = re.compile(r"""\sbgcolor\s*=\s*["']?\s*(\#?[0-9a-z]+)""", re.IGNORECASE)


def _find_paper(color: str) -> int:
    """Get which of PAPER_LIMITS a color belongs to, or -1 if it isn't white or a light gray."""
    color = _NAMED_PAPERS.get(color.lower(), color)
    if color.lower().startswith("rgb"):
        parts = [int(part) for part in re.findall(r"\d+", color)]
    else:
        digits = color.lstrip("#")
        if len(digits) == 3:
            digits = "".join(digit * 2 for digit in digits)
        if not re.fullmatch(r"[0-9a-fA-F]{6}", digits):
            return -1
        parts = [int(digits[i:i + 2], 16) for i in (0, 2, 4)]
    if len(parts) != 3 or max(parts) - min(parts) > 12:
        return -1
    return next((i for i, limit in enumerate(PAPER_LIMITS) if min(parts) >= limit), -1)


def name_papers(html: str) -> tuple[str, str]:
    """Let the white and light gray backgrounds in an email be changed by the CSS variables --paper-0 and up.

    Without these, they stay as they are. Only for display. Returns (html, style rules to add).
    """
    def replace(match):
        paper = _find_paper(match.group(2))
        return match.group(0) if paper < 0 else f"{match.group(1)}var(--paper-{paper}, {match.group(2)})"

    html = _STYLE.sub(lambda match: match.group(1) + _BACKGROUND.sub(replace, match.group(2)), html)
    rules = []
    for color in sorted(set(_BGCOLOR.findall(html))):
        paper = _find_paper(color)
        if paper >= 0:
            value = _NAMED_PAPERS.get(color.lower()) or "#" + color.lstrip("#")
            rules.append(f'[bgcolor="{color}" i] {{ background-color: var(--paper-{paper}, {value}); }}')
    return html, " ".join(rules)


def with_content_policy(html: str, allow_images: bool) -> str:
    """Tell the browser engine what an email may load: only images, and remote ones only if allowed.

    Security: unlike block_remote_images(), this can't be avoided by unusual HTML.
    """
    sources = "data: https: http:" if allow_images else "data:"
    policy = ('<meta http-equiv="Content-Security-Policy" '
              f'content="default-src \'none\'; style-src \'unsafe-inline\'; img-src {sources}">')
    # Before everything it applies to, but after the doctype, which changes the layout
    start = re.match(r'\s*<!doctype[^>]*>', html, re.IGNORECASE)
    end = start.end() if start else 0
    return html[:end] + policy + html[end:]


def block_remote_images(html: str) -> str:
    """Block remote images to prevent tracking pixels and IP leakage.

    Security: Remote images are commonly used for email tracking:
    - Tracking pixels (1x1 images) confirm when/if an email was opened
    - Remote images reveal your IP address to the sender
    - Some tracking pixels include unique IDs per recipient

    This function replaces remote image URLs with about:blank.
    Keeps data: URLs for inline images (these are already in the email).
    """
    if not html:
        return html

    # Block remote image sources (http, https, protocol-relative)
    # Keep data: URLs as they're inline images, not remote
    html = re.sub(
        r'(<img[^>]*\s+src\s*=\s*["\']?)\s*(https?://[^"\'>\s]*|//[^"\'>\s]*)',
        r'\1about:blank',
        html, flags=re.IGNORECASE
    )

    # Also block remote sources in srcset
    html = re.sub(
        r'(<img[^>]*\s+srcset\s*=\s*["\'])[^"\']*(["\'])',
        r'\1\2',
        html, flags=re.IGNORECASE
    )

    # Block remote background images in inline styles
    html = re.sub(
        r'(style\s*=\s*["\'][^"\']*background[^:]*:\s*url\s*\(\s*["\']?)\s*(https?://[^"\')\s]*|//[^"\')\s]*)',
        r'\1about:blank',
        html, flags=re.IGNORECASE
    )

    return html


def sanitize_html(html: str) -> str:
    """Sanitize HTML email content to prevent XSS attacks.

    Removes:
    - script, iframe, object, embed, link, meta, base, form tags
    - Event handlers (onclick, onerror, onload, etc.)
    - javascript: and data: URLs
    - style tags (can contain CSS expressions)
    """
    for _ in range(_MAX_PASSES if html else 0):
        cleaned = _sanitize_once(html)
        if cleaned == html:
            return html
        html = cleaned  # Removing something can put a new tag together, like <scr<script></script>ipt>
    return html_module.escape(html) if html else html


# A tag, to leave alone what is in its attributes, or a comment as browsers see it. Then the markers around
# parts that Outlook ignores and others show.
_TAG_OR_COMMENT = re.compile(
    r"""(<[a-z/](?:[^<>"']|"[^"]*"|'[^']*')*>)|<!--(?:-?>|.*?(?:--!?>|\Z))|<!\[(?:if\b[^>]*|endif)\]>""",
    re.IGNORECASE | re.DOTALL)


def clean_for_quote(html: str) -> str:
    """Sanitize the HTML of an email, and remove its hidden comments, to quote it in another one.

    Outlook puts second copies of images in comments. These would be sent along, and listed as attachments.
    """
    html = sanitize_html(html)
    if not html:
        return html
    cleaned = _TAG_OR_COMMENT.sub(lambda match: match.group(1) or "", html)
    # Removing a comment can put a new tag together
    return cleaned if cleaned == html else sanitize_html(cleaned)


# A web address in text. Quotes and angle brackets end it.
_ADDRESS = re.compile(r"""(?<![\w@./-])(?:https?://(?=\w)|www\.(?=[\w-]+\.\w))[^\s<>"“”«»\u200b]{1,4000}""", re.IGNORECASE)
_LINK_TAG = re.compile(r"<(/?)a\b([^>]*)", re.IGNORECASE)
_BRACKETS = {")": "(", "]": "[", "}": "{"}


def _link_address(match) -> str:
    """Make a link of a web address, without the punctuation of the sentence around it."""
    address = match.group()
    while address[-1] in ".,;:!?'’*|" or address.count(address[-1]) > address.count(
            _BRACKETS.get(address[-1], address[-1])):
        address = address[:-1]
    target = address if "://" in address else "https://" + address
    rest = match.group()[len(address):]
    return (f'<a href="{html_module.escape(target)}">{html_module.escape(address, quote=False)}</a>'
            f"{html_module.escape(rest, quote=False)}")


def link_addresses(html: str) -> str:
    """Make links of the web addresses in the text of cleaned HTML. Only for display."""
    result = []
    in_link = in_title = False
    position = 0

    def add_text(text):
        nonlocal in_link
        if "<" in text:  # Not a complete tag, so this may not be text
            for closing, attributes in _LINK_TAG.findall(text):
                in_link = not closing
        elif not in_link and not in_title and _ADDRESS.search(text):
            pieces, end = [], 0
            text = html_module.unescape(text)
            for match in _ADDRESS.finditer(text):
                pieces += [html_module.escape(text[end:match.start()], quote=False), _link_address(match)]
                end = match.end()
            text = "".join(pieces) + html_module.escape(text[end:], quote=False)
        result.append(text)

    for match in _TAG_OR_COMMENT.finditer(html):
        if match.start() > position:
            add_text(html[position:match.start()])
        position = match.end()
        tag = match.group()
        result.append(tag)
        link = _LINK_TAG.match(tag)
        if link:  # Without an address, it only marks a place
            in_link = not link.group(1) and re.search(r"\bhref\b", link.group(2), re.IGNORECASE) is not None
        elif re.match(r"<(?:/?title|/head|body)\b", tag, re.IGNORECASE):
            in_title = tag[:6].lower() == "<title"
    add_text(html[position:])
    return "".join(result)


def _sanitize_once(html: str) -> str:

    # Remove dangerous tags completely (including contents for script/style)
    # Tags whose content should be removed entirely
    for tag in ['script', 'style']:
        html = re.sub(
            rf'<{tag}\b[^>]*>.*?(?:</{tag}\s*>|\Z)',
            '', html, flags=re.IGNORECASE | re.DOTALL
        )

    # Tags to remove (but keep content for some)
    dangerous_tags = ['iframe', 'object', 'embed', 'link', 'meta', 'base', 'form', 'input', 'button', 'textarea']
    for tag in dangerous_tags:
        # Remove opening tags
        html = re.sub(rf'<{tag}[^>]*>', '', html, flags=re.IGNORECASE)
        # Remove closing tags
        html = re.sub(rf'</{tag}>', '', html, flags=re.IGNORECASE)

    # Remove event handlers (on* attributes)
    html = re.sub(
        r'(<[a-z][^>]*?)[\s/"\']on\w+\s*=\s*(?:"[^"]*"|\'[^\']*\'|[^\s>]+)',
        r'\1 ', html, flags=re.IGNORECASE
    )
    html = re.sub(
        r'\s+on\w+\s*=\s*(?:"[^"]*"|\'[^\']*\'|[^\s>]+)',
        '', html, flags=re.IGNORECASE
    )

    # Remove javascript: URLs
    html = re.sub(
        r'(href|src|action)\s*=\s*["\']?\s*javascript:[^"\'>\s]*["\']?',
        r'\1=""', html, flags=re.IGNORECASE
    )

    # Remove dangerous data: URLs (can embed scripts) but allow images
    # Block: data:text/html, data:application/javascript, etc.
    # Allow: data:image/png, data:image/jpeg, data:image/gif, data:image/webp, data:image/svg+xml
    html = re.sub(
        r'(href|src)\s*=\s*["\']?\s*data:(?!image/)[^"\'>\s]*["\']?',
        r'\1=""', html, flags=re.IGNORECASE
    )

    return html
