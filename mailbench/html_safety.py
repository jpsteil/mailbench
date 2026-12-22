"""Cleaning of HTML from received emails before it is displayed or quoted."""

import re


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
    if not html:
        return html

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
