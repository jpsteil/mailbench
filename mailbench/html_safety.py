"""Cleaning of HTML from received emails before it is displayed or quoted."""

import html as html_module
import re

_MAX_PASSES = 20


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
