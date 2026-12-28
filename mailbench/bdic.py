"""Writes the dictionary files (.bdic) that the spell checker of Qt WebEngine reads.

The format is Chromium's: a header, the rules for word endings, and all words as a tree of bytes.
Numbers are little-endian, and offsets count from the start of the file unless noted.
"""

import hashlib
import struct
from typing import Iterable

_NO_RULES = 0
_MAX_LISTED = 15  # Branches of a node that lists them one by one


def _lines(lines: Iterable[str]) -> bytes:
    return b"".join(line.encode() + b"\0" for line in lines) + b"\0"


def _leaf(rest: bytes, rules: int) -> bytes:
    """The end of a word, with its last letters if no other word shares them."""
    flag = 0x40 if rest else 0
    return bytes((flag | rules >> 8, rules & 0xFF)) + (rest + b"\0" if rest else b"")


def _node(words: list[tuple[bytes, int]], start: int, end: int, depth: int, position: int) -> bytes:
    """Write the words from start to end, which begin with the same letters, up to depth."""
    if end - start == 1:
        word, rules = words[start]
        return _leaf(word[depth:], rules)

    groups = []  # (letter, start, end), where 0 is the end of a word
    while start < end:
        word = words[start][0]
        letter = word[depth] if len(word) > depth else 0
        stop = start + 1
        while stop < end and len(words[stop][0]) > depth and words[stop][0][depth] == letter:
            stop += 1
        groups.append((letter, start, stop))
        start = stop

    def children(place: int) -> list[bytes]:
        result = []
        for letter, first, last in groups:
            child = _node(words, first, last, depth + 1 if letter else depth, place)
            result.append(child)
            place += len(child)
        return result

    if len(groups) <= _MAX_LISTED:
        # Positions matter only below large nodes, so the size of this one can be guessed first
        for size, kind, form in ((1, 0xE0, "<BB"), (2, 0xF0, "<BH")):
            table = 1 + len(groups) * (1 + size)
            parts = children(position + table)
            if sum(map(len, parts)) < 256 ** size:
                result, offset = bytes((kind | len(groups),)), 0
                for (letter, _, _), part in zip(groups, parts):
                    result += struct.pack(form, letter, offset)
                    offset += len(part)
                return result + b"".join(parts)

    # A table of all letters between the first and the last, with places in the file
    ends_here = groups[0][0] == 0
    letters = groups[1:] if ends_here else groups
    first, last = letters[0][0], letters[-1][0]
    count = last - first + 1
    place = position + 3 + 4 * (ends_here + count)
    parts = children(place)
    table = dict.fromkeys(range(first, last + 1), 0)
    for (letter, _, _), part in zip(groups, parts):
        table[letter] = place
        place += len(part)
    entries = ([table.pop(0)] if ends_here else []) + [table[letter] for letter in range(first, last + 1)]
    return (bytes((0xC2 | ends_here, first, count)) + struct.pack(f"<{len(entries)}I", *entries) + b"".join(parts))


def make_bdic(words: dict[str, str], rules: str = "") -> bytes:
    """Make a dictionary from words with their flags, and the rules of a Hunspell .aff file for those flags."""
    affixes, replacements, other = [], [], []
    for line in rules.splitlines():
        parts = line.split("#")[0].split()
        if not parts or parts[0] in ("SET", "AF", "AM"):
            continue
        if parts[0] in ("PFX", "SFX"):
            affixes.append(" ".join(parts[:5]))
        elif parts[0] == "REP":
            if len(parts) > 2:  # Not the count
                replacements += [part.replace("_", " ") for part in parts[1:3]]
        else:
            other.append(" ".join(parts))

    groups = sorted(set(words.values()) - {""})
    numbers = {"": _NO_RULES, **{group: i for i, group in enumerate(groups, 1)}}
    if len(groups) > 0x1FFE:
        raise ValueError("Too many combinations of flags")
    entries = sorted((word.encode(), numbers[flags]) for word, flags in words.items() if word)
    if not entries:
        raise ValueError("No words")

    aff_offset = 32
    offsets, body = [], b"\n\n"
    for table in ([f"AF {len(groups)}"] + [f"AF {group}" for group in groups], affixes, replacements, other):
        offsets.append(aff_offset + 16 + len(body))
        body += _lines(table)
    dic_offset = aff_offset + 16 + len(body)
    body = struct.pack("<4I", *offsets) + body
    body += _node(entries, 0, len(entries), 0, dic_offset)
    digest = hashlib.md5(body, usedforsecurity=False).digest()
    return struct.pack("<4s2H2I", b"BDic", 2, 0, aff_offset, dic_offset) + digest + body


def read_words(dic: str) -> dict[str, str]:
    """Read the words of a Hunspell .dic file, with their flags."""
    words = {}
    for line in dic.splitlines()[1:]:  # After the count
        word, _, flags = line.split("\t")[0].strip().partition("/")
        if word:
            words[word] = "".join(sorted(set(words.get(word, "") + flags)))
    return words
