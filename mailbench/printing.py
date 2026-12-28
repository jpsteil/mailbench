"""Printing received emails, or saving them as PDF files."""

import html
import logging
import re
from typing import Callable, Optional

from PySide6.QtCore import QLocale, QMarginsF, QObject, Qt, QTimer, QUrl
from PySide6.QtGui import QPageLayout, QPageSize, QTextDocument
from PySide6.QtPrintSupport import QPrinter

from mailbench.html_safety import block_remote_images, sanitize_html, with_content_policy
from mailbench.views.widgets import format_full_date

try:
    from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineScript, QWebEngineSettings
    from PySide6.QtWebEngineWidgets import QWebEngineView
    HAS_WEBENGINE = True
except ImportError:
    HAS_WEBENGINE = False

log = logging.getLogger(__name__)

_LOAD_SECONDS = 20  # For the images
_FIT_SECONDS = 3
_PIXELS_PER_INCH = 96  # Of web pages

# Makes the content smaller if it's wider than the paper
_FIT_SCRIPT = """(() => {
    const root = document.documentElement, width = root.clientWidth;
    const needed = Math.max(root.scrollWidth, document.body.scrollWidth);
    if (needed > width) document.body.style.zoom = Math.max(0.4, width / needed);
    return needed;
})()"""

_STYLE = """<style>
body { font-family: sans-serif; margin: 0; }
p { margin: 0.3em 0; }
img { max-width: 100%; height: auto; }
table { max-width: 100%; }
pre { white-space: pre-wrap; }
.mailbench-header { font: 10pt sans-serif; color: #000; border-bottom: 1px solid #999; margin: 0 0 14px; padding: 0 0 10px; }
.mailbench-header h1 { font: bold 15pt sans-serif; margin: 0 0 8px; }
.mailbench-header td { padding: 1px 12px 1px 0; vertical-align: top; }
</style>"""


def _header(message: dict, details: dict) -> str:
    name, email = message.get("sender_name") or "", message.get("sender_email") or ""
    rows = [
        ("From", f"{name} <{email}>" if name and email and name != email else name or email),
        ("Date", format_full_date(message.get("date_received") or "")),
        ("To", details.get("to") or ""),
        ("CC", details.get("cc") or ""),
        ("Attachments", ", ".join(a.get("name") or "attachment" for a in details.get("attachments") or [])),
    ]
    cells = "".join(f"<tr><td><b>{title}</b></td><td>{html.escape(text)}</td></tr>" for title, text in rows if text)
    subject = html.escape(message.get("subject") or "(No Subject)")
    return f'<div class="mailbench-header"><h1>{subject}</h1><table>{cells}</table></div>'


def document(message: dict, details: dict, allow_images: bool) -> str:
    """Make a page of an email with its subject, sender and recipients above it. Quoted emails are included."""
    body = details.get("body") or ""
    if details.get("body_type", "text") == "html":
        body = sanitize_html(body)
        if not allow_images:
            body = block_remote_images(body)
    else:
        body = f'<div style="white-space: pre-wrap; overflow-wrap: anywhere;">{html.escape(body)}</div>'
    header = _header(message, details)
    start = re.search(r"<body\b[^>]*>", body, re.IGNORECASE)
    if start:
        body = body[:start.end()] + _STYLE + header + body[start.end():]
    else:
        body = f"<html><body>{_STYLE}{header}{body}</body></html>"
    return with_content_policy(body, allow_images)


def pdf_name(subject: str) -> str:
    """Make a file name from a subject."""
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', " ", subject or "")
    return (re.sub(r"\s+", " ", name).strip(" .")[:80].strip(" .") or "Email") + ".pdf"


def _page_layout() -> QPageLayout:
    imperial = QLocale.system().measurementSystem() == QLocale.MeasurementSystem.ImperialUSSystem
    size = QPageSize(QPageSize.PageSizeId.Letter if imperial else QPageSize.PageSizeId.A4)
    return QPageLayout(size, QPageLayout.Orientation.Portrait, QMarginsF(15, 15, 15, 15), QPageLayout.Unit.Millimeter)


def prepare(printer: QPrinter):
    """Set the page size and margins to start with."""
    printer.setPageLayout(_page_layout())


class PrintJob(QObject):
    """Prints a page to a printer, or to a PDF file if it is a path. Calls on_done(success) once."""

    def __init__(self, parent: QObject, page: str, target, on_done: Callable):
        super().__init__(parent)
        self._target = target
        self._on_done: Optional[Callable] = on_done
        self._view = None
        self._started = False
        if HAS_WEBENGINE:
            QTimer.singleShot(0, self, lambda: self._load(page))
        else:
            QTimer.singleShot(0, self, lambda: self._print_text(page))

    def _load(self, page: str):
        # Not the view that shows the email, as that can be dark, and hides quoted emails
        self._view = QWebEngineView()
        content = QWebEnginePage(self._view)
        self._view.setPage(content)
        settings = content.settings()
        settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, False)  # Security
        settings.setAttribute(QWebEngineSettings.WebAttribute.PrintElementBackgrounds, True)
        content.loadFinished.connect(self._fit)
        content.pdfPrintingFinished.connect(lambda path, success: self._finish(success))
        self._view.printFinished.connect(self._finish)
        width = _page_layout().paintRect(QPageLayout.Unit.Inch).width()
        self._view.resize(int(width * _PIXELS_PER_INCH), 1000)
        self._view.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)  # It needs a size to be measured
        self._view.show()
        content.setHtml(page, QUrl("about:blank"))
        QTimer.singleShot(_LOAD_SECONDS * 1000, self, self._fit)  # Without the images that are still missing

    def _fit(self, *_):
        if self._started or not self._view:
            return
        # Security: apart from the scripts of emails, which stay off
        world = QWebEngineScript.ScriptWorldId.ApplicationWorld.value
        self._view.page().runJavaScript(_FIT_SCRIPT, world, self._print)
        QTimer.singleShot(_FIT_SECONDS * 1000, self, self._print)

    def _print(self, *_):
        if self._started or not self._view:
            return
        self._started = True
        if isinstance(self._target, QPrinter):
            self._view.print(self._target)
        else:
            self._view.page().printToPdf(self._target, _page_layout())

    def _print_text(self, page: str):
        printer = self._target
        if not isinstance(printer, QPrinter):
            printer = QPrinter()
            prepare(printer)
            printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
            printer.setOutputFileName(self._target)
        text = QTextDocument()
        text.setHtml(page)
        text.print_(printer)
        self._finish(printer.printerState() != QPrinter.PrinterState.Error)

    def _finish(self, success: bool):
        on_done, self._on_done = self._on_done, None
        if not on_done:
            return
        if self._view:
            self._view.deleteLater()
            self._view = None
        self.deleteLater()
        on_done(success)
