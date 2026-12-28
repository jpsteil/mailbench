"""Formatting and parsing of email address lists."""

import re

_NEEDS_QUOTES = re.compile(r'[,;:<>@"()\[\]\\]')


def clean_name(name: str) -> str:
    """Remove the single quotes that Outlook puts around some names."""
    name = name.strip()
    while len(name) >= 2 and name[0] == name[-1] == "'":
        name = name[1:-1].strip()
    return name


def format_address(name: str, email: str) -> str:
    """Format as 'Name <email>', quoting names that contain special characters."""
    name = clean_name(name or "")
    if not name:
        return email
    if _NEEDS_QUOTES.search(name):
        name = '"' + name.replace('\\', '\\\\').replace('"', '\\"') + '"'
    return f"{name} <{email}>"


def separator_positions(text: str) -> list[int]:
    """Positions of the commas/semicolons separating addresses, ignoring quoted ones."""
    positions = []
    quoted = in_brackets = False
    i = 0
    while i < len(text):
        char = text[i]
        if quoted:
            if char == '\\':
                i += 1
            elif char == '"':
                quoted = False
        elif char == '"':
            quoted = True
        elif char == '<':
            in_brackets = True
        elif char == '>':
            in_brackets = False
        elif char in ',;' and not in_brackets:
            positions.append(i)
        i += 1
    return positions


def split_addresses(text: str) -> list[str]:
    """Split an address list, keeping quoted names like '"Smith, John" <j@x.com>' whole."""
    parts = []
    start = 0
    for position in separator_positions(text) + [len(text)]:
        part = text[start:position].strip()
        if part:
            parts.append(part)
        start = position + 1
    return parts


def parse_email_address(addr: str) -> tuple[str, str]:
    """Parse 'email', '<email>', 'Name <email>' or '"Name" <email>' into (name, email)."""
    addr = addr.strip()
    match = re.match(r'^(.*?)\s*<([^<>]+)>$', addr, re.DOTALL)
    if not match:
        return ("", addr)
    name = match.group(1).strip()
    if len(name) >= 2 and name[0] == name[-1] == '"':
        name = re.sub(r'\\(.)', r'\1', name[1:-1])
    return (clean_name(name), match.group(2).strip())


def is_valid_address(addr: str) -> bool:
    """Check that an entry holds one plausible email address."""
    return bool(re.fullmatch(r'[^\s@<>",;]+@[^\s@<>",;]+', parse_email_address(addr)[1]))
