"""Getting the text of attachments, or a picture of them.

Files from strangers can be broken on purpose, so they are opened in a process of their own.
"""

import base64
import json
import os
import subprocess
import sys
import zipfile
from email import message_from_bytes, policy
from io import BytesIO
from xml.etree import ElementTree

from mailbench.mail_text import body_to_text

MAX_FILE_SIZE = 50_000_000
_MAX_UNPACKED = 300_000_000
_MAX_STORED_TEXT = 2_000_000
_MAX_PICTURE = 1500  # Pixels
_MAX_PICTURES = 5
_TIMEOUT = 60
_TEXTS = {".txt", ".csv", ".tsv", ".log", ".md", ".json", ".xml", ".ics", ".vcf", ".yaml", ".yml", ".ini", ".sql",
          ".edi", ".py", ".js", ".css", ".sh", ".bat", ".ps1"}
_PICTURES = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".tif", ".tiff"}


class AttachmentError(Exception):
    """Something that the user can be told."""


def read_attachment(name: str, content: bytes) -> dict:
    """Read a file. Returns {"text": str} or {"pictures": [JPEG data], "pages": number}, or raises AttachmentError."""
    if len(content) > MAX_FILE_SIZE:
        raise AttachmentError(f"{name} is too large to read ({len(content) // 1_000_000} MB)")
    try:
        result = subprocess.run([sys.executable, "-m", "mailbench.attachment_text", name.replace("\0", "")],
                                input=content, capture_output=True, timeout=_TIMEOUT,
                                env={**os.environ, "QT_QPA_PLATFORM": "offscreen"})
        answer = json.loads(result.stdout)
    except subprocess.TimeoutExpired:
        raise AttachmentError(f"{name} took too long to read") from None
    except ValueError:
        raise AttachmentError(f"{name} could not be read. It may be damaged.") from None
    if "error" in answer:
        raise AttachmentError(answer["error"])
    if "pictures" in answer:
        answer["pictures"] = [base64.b64decode(picture) for picture in answer["pictures"]]
    return answer


def extract(name: str, content: bytes) -> dict:
    """Read a file in this process."""
    suffix = os.path.splitext(name.lower())[1]
    if suffix == ".pdf" or content[:5] == b"%PDF-":
        return _read_pdf(name, content)
    if suffix in _PICTURES:
        from PySide6.QtGui import QImage
        picture = QImage.fromData(content)
        if picture.isNull():
            raise AttachmentError(f"{name} is not a picture that can be shown")
        return {"pictures": [_encode(picture)], "pages": 1}
    if suffix in _TEXTS:
        return {"text": _decode(content)}
    if suffix in (".html", ".htm"):
        return {"text": body_to_text(_decode(content), True, with_quotes=True)[0]}
    if suffix == ".eml":
        return {"text": _read_email(content)}
    if suffix in (".docx", ".docm", ".pptx", ".pptm", ".xlsx", ".xlsm", ".zip"):
        with zipfile.ZipFile(BytesIO(content)) as archive:
            if suffix == ".zip":
                return {"text": "Files in it:\n" + "\n".join(archive.namelist())}
            if sum(info.file_size for info in archive.infolist()) > _MAX_UNPACKED:
                raise AttachmentError(f"{name} is too large to read")
            if suffix.startswith(".doc"):
                return {"text": _read_docx(archive)}
            if suffix.startswith(".ppt"):
                return {"text": _read_pptx(archive)}
        return {"text": _read_xlsx(content)}
    raise AttachmentError(f"Files like {name} can't be read. PDF, Word (docx), Excel (xlsx), PowerPoint (pptx), "
                          "pictures, and text files can.")


def _decode(content: bytes) -> str:
    for encoding in ("utf-16",) if content[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1252"):
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            pass
    return content.decode("latin-1")


def _encode(picture) -> str:
    from PySide6.QtCore import QBuffer, QIODevice, Qt
    from PySide6.QtGui import QImage, QPainter
    if max(picture.width(), picture.height()) > _MAX_PICTURE:
        picture = picture.scaled(_MAX_PICTURE, _MAX_PICTURE, Qt.AspectRatioMode.KeepAspectRatio,
                                 Qt.TransformationMode.SmoothTransformation)
    page = QImage(picture.size(), QImage.Format.Format_RGB32)  # Transparent parts would be black
    page.fill(Qt.GlobalColor.white)
    painter = QPainter(page)
    painter.drawImage(0, 0, picture)
    painter.end()
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    page.save(buffer, "JPEG", 85)
    return base64.b64encode(bytes(buffer.data())).decode()


def _read_pdf(name: str, content: bytes) -> dict:
    from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QSize
    from PySide6.QtPdf import QPdfDocument
    data = QByteArray(content)
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.ReadOnly)
    document = QPdfDocument()
    document.load(buffer)
    if document.status() != QPdfDocument.Status.Ready:
        if document.error() == QPdfDocument.Error.IncorrectPassword:
            raise AttachmentError(f"{name} is protected with a password")
        raise AttachmentError(f"{name} could not be read. It may be damaged.")
    count = document.pageCount()
    pages = []
    for i in range(count):
        pages.append(document.getAllText(i).text().replace("\r\n", "\n").strip())
        if sum(map(len, pages)) > _MAX_STORED_TEXT:
            break
    if sum(map(len, pages)) >= 20 * count:
        return {"text": "\n\n".join(f"[Page {i}]\n{text}" for i, text in enumerate(pages, 1))}
    pictures = []  # It was scanned
    for i in range(min(count, _MAX_PICTURES)):
        size = document.pagePointSize(i)
        scale = _MAX_PICTURE / max(size.width(), size.height(), 1)
        pictures.append(_encode(document.render(i, QSize(max(1, round(size.width() * scale)),
                                                        max(1, round(size.height() * scale))))))
    return {"pictures": pictures, "pages": count}


def _read_email(content: bytes) -> str:
    mail = message_from_bytes(content, policy=policy.default)
    lines = [f"{key}: {mail[key]}" for key in ("From", "To", "Cc", "Date", "Subject") if mail[key]]
    body = mail.get_body(("html", "plain"))
    if body:
        lines += ["", body_to_text(body.get_content(), body.get_content_subtype() == "html", with_quotes=True)[0]]
    files = [part.get_filename() or "attachment" for part in mail.iter_attachments()]
    return "\n".join(lines + (["", "Attachments: " + ", ".join(files)] if files else []))


def _local(element) -> str:
    return element.tag.rpartition("}")[2]


def _text_of(element) -> str:
    """Get the text of a paragraph in a Word or PowerPoint file."""
    parts = []
    for item in element.iter():
        kind = _local(item)
        if kind == "t":
            parts.append(item.text or "")
        elif kind == "tab":
            parts.append("\t")
        elif kind in ("br", "cr"):
            parts.append("\n")
    return "".join(parts)


def _blocks(element) -> list[str]:
    """Get the paragraphs, and the rows of tables, in their order."""
    result = []
    for item in element:
        kind = _local(item)
        if kind == "p":
            result.append(_text_of(item))
        elif kind == "tr":
            result.append(" | ".join(" ".join(filter(None, _blocks(cell))) for cell in item if _local(cell) == "tc"))
        else:
            result += _blocks(item)
    return result


def _read_docx(archive: zipfile.ZipFile) -> str:
    return "\n".join(_blocks(ElementTree.fromstring(archive.read("word/document.xml"))))


def _read_pptx(archive: zipfile.ZipFile) -> str:
    slides = [name for name in archive.namelist() if name.startswith("ppt/slides/slide") and name.endswith(".xml")]
    slides.sort(key=lambda name: int("".join(filter(str.isdigit, name)) or 0))
    return "\n\n".join(f"[Slide {i}]\n" + "\n".join(filter(None, _blocks(ElementTree.fromstring(archive.read(name)))))
                       for i, name in enumerate(slides, 1))


def _read_xlsx(content: bytes) -> str:
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise AttachmentError("Excel files need the openpyxl library: pipx inject mailbench openpyxl") from None
    book = load_workbook(BytesIO(content), read_only=True, data_only=True)
    lines, size = [], 0
    for sheet in book.worksheets:
        lines.append(f"[Sheet {sheet.title}]")
        for row in sheet.iter_rows(values_only=True):
            values = ["" if value is None else str(value) for value in row]
            while values and not values[-1]:
                values.pop()
            if values:
                lines.append("\t".join(values))
                size += len(lines[-1])
            if size > _MAX_STORED_TEXT:
                return "\n".join(lines)
        lines.append("")
    return "\n".join(lines)


def main():
    name = sys.argv[1]
    try:
        answer = extract(name, sys.stdin.buffer.read())
        if "text" in answer:
            # Half of a character pair, as in some PDF files, can't be stored
            answer["text"] = answer["text"].encode("utf-8", "replace").decode()[:_MAX_STORED_TEXT].strip()
    except AttachmentError as e:
        answer = {"error": str(e)}
    except Exception as e:
        answer = {"error": f"{name} could not be read ({type(e).__name__}). It may be damaged or protected."}
    sys.stdout.write(json.dumps(answer))


if __name__ == "__main__":
    main()
