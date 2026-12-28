"""Makes the spell check dictionary that comes with Mailbench from a Hunspell one.

Run from the project folder, with the hunspell-en-us package installed:
    venv/bin/python -m tools.make_dictionary
"""

import shutil
from pathlib import Path

from mailbench.bdic import make_bdic, read_words

SOURCE = Path("/usr/share/hunspell")
LICENSE = Path("/usr/share/doc/hunspell-en-us/copyright")
TARGET = Path(__file__).parent.parent / "mailbench" / "resources" / "dictionaries"

if __name__ == "__main__":
    TARGET.mkdir(exist_ok=True)
    words = read_words((SOURCE / "en_US.dic").read_text("utf-8"))
    content = make_bdic(words, (SOURCE / "en_US.aff").read_text("utf-8"))
    (TARGET / "en-US.bdic").write_bytes(content)
    shutil.copyfile(LICENSE, TARGET / "en-US-LICENSE.txt")
    print(f"{len(words)} words, {len(content)} bytes")
