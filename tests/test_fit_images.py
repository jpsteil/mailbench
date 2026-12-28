"""Tests for fitting wide pictures to the reading pane, in the real browser engine. Everything stays offline."""

import base64
import json
import unittest
from unittest import mock

from PySide6.QtCore import QBuffer, QPoint, Qt
from PySide6.QtGui import QColor, QImage
from PySide6.QtTest import QTest
from PySide6.QtWebEngineCore import QWebEngineSettings
from PySide6.QtWebEngineWidgets import QWebEngineView

from mailbench import app as app_module
from tests.test_review_fixes import destroy, qapp, spin, tearDownModule, wait  # noqa: F401


def picture(width, height) -> str:
    """Get the address of a picture with a dark left half."""
    image = QImage(width, height, QImage.Format.Format_RGB32)
    image.fill(QColor("orange"))
    for x in range(width // 2):
        for y in range(height):
            image.setPixelColor(x, y, QColor("navy"))
    buffer = QBuffer()
    buffer.open(QBuffer.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return "data:image/png;base64," + base64.b64encode(bytes(buffer.data())).decode()


WIDE = picture(1200, 300)
LOGO = picture(200, 50)


class FitTests(unittest.TestCase):
    def setUp(self):
        self.view = QWebEngineView()
        self.addCleanup(destroy, self.view)
        self.view.setPage(app_module.SafeLinkPage(self.view))
        self.view.settings().setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, False)
        self.view.resize(800, 600)
        self.view.show()

    def run_js(self, code):
        result = []
        self.view.page().runJavaScript(f"JSON.stringify({code})", 1, result.append)
        wait(lambda: result)
        return json.loads(result[0]) if result[0] else None

    def display(self, body):
        loaded = []
        connection = self.view.loadFinished.connect(loaded.append)
        self.view.setHtml(app_module.display_html(body, "S", False)[0])
        wait(lambda: loaded)
        self.view.loadFinished.disconnect(connection)
        wait(lambda: self.run_js("[...document.images].every(i => i.complete)"))
        spin(0.1)

    def sizes(self) -> list:
        return self.run_js("[...document.images].map(i => [Math.round(i.getBoundingClientRect().width),"
                           " Math.round(i.getBoundingClientRect().height)])")

    def overflow(self) -> float:
        return self.run_js("document.documentElement.scrollWidth - document.documentElement.clientWidth")

    def click(self, x, y):
        QTest.mouseMove(self.view.focusProxy(), QPoint(x, y))
        QTest.mouseClick(self.view.focusProxy(), Qt.MouseButton.LeftButton, pos=QPoint(x, y))
        spin(0.2)

    def test_follows_the_width(self):
        for tag in (f'<img src="{WIDE}">', f'<img src="{WIDE}" width="1200" height="300">',
                    f'<img src="{WIDE}" style="width:1200px;height:300px">',
                    f'<table><tr><td><blockquote><img src="{WIDE}"></blockquote></td></tr></table>'):
            with self.subTest(tag.replace(WIDE, "")):
                self.view.resize(800, 600)
                self.display(tag)
                wait(lambda: self.sizes()[0][0] < 800)
                (width, height), = self.sizes()
                self.assertTrue(650 < width < 800, width)
                self.assertAlmostEqual(width / height, 4, delta=0.05)
                self.assertEqual(self.overflow(), 0)
                self.view.resize(500, 600)
                wait(lambda: self.sizes()[0][0] < 500)
                self.assertEqual(self.overflow(), 0)
                self.view.resize(1500, 600)  # Never larger than it is
                wait(lambda: self.sizes() == [[1200, 300]])

    def test_every_email(self):
        for _ in range(8):
            self.display(f'<img src="{WIDE}">')
            self.assertLess(self.sizes()[0][0], 800)

    def test_zoom(self):
        self.display(f'<img src="{WIDE}">')
        self.view.setZoomFactor(1.5)
        wait(lambda: self.sizes()[0][0] < 540)
        self.assertEqual(self.overflow(), 0)

    def test_the_rest_stays(self):
        words = "some words next to it " * 40
        for body, size in (
            (f'<table><tr><td><img src="{LOGO}"></td><td>{words}</td></tr></table>', [200, 50]),
            (f'<img src="{WIDE}" height="50">', [200, 50]),  # Shown small
            (f'<table width="600" cellpadding="0" cellspacing="0"><tr><td><img src="{WIDE}" width="600"></td></tr></table>', [600, 150]),
            (f'<img src="{WIDE}" style="width:100%;max-width:640px">', [640, 160]),
            (f'<img src="{WIDE}" style="max-width:640px">', [640, 160]),
            (f'<img src="{WIDE}" height="150">', [600, 150]),
            (f'<img src="{WIDE}" width="600" height="100">', [600, 100]),  # Its shape stays, too
        ):
            with self.subTest(body.replace(WIDE, "").replace(LOGO, "")):
                self.display(body)
                self.assertEqual(self.sizes(), [size])

    def test_folded_message(self):
        self.display(f'<details class="mailbench-quote"><summary>...</summary><img src="{WIDE}"></details>')
        self.click(20, 25)
        wait(lambda: 700 < self.sizes()[0][0] < 800)

    def test_click(self):
        self.display(f'<img src="{WIDE}">')
        self.click(600, 60)
        self.assertEqual(self.sizes(), [[1200, 300]])
        # The clicked spot is still under the mouse
        spot = self.run_js("(600 - document.images[0].getBoundingClientRect().left) / 1200")
        self.assertAlmostEqual(spot, 600 / 794, delta=0.02)
        self.assertEqual(self.run_js("document.images[0].style.cursor"), "zoom-out")
        self.click(600, 60)
        self.assertLess(self.sizes()[0][0], 800)
        self.assertEqual(self.overflow(), 0)

    def test_click_when_it_fits(self):
        self.display(f'<img src="{WIDE}" width="600">')
        self.click(100, 60)
        self.assertEqual(self.sizes(), [[600, 150]])
        self.assertEqual(self.run_js("document.images[0].style.cursor"), "")

    def test_link_still_opens(self):
        self.display(f'<a href="https://x.com/a"><img src="{WIDE}"></a>')
        with mock.patch.object(app_module, "show_link_warning", return_value=False) as asked:
            self.click(100, 60)
            wait(lambda: asked.called)
        self.assertEqual(asked.call_args.args[0], "https://x.com/a")
        self.assertLess(self.sizes()[0][0], 800)

    def test_scripts_of_emails_stay_off(self):
        self.view.setHtml(f'<body><img src="{WIDE}" onload="document.title=1"><script>document.title = 2</script></body>')
        wait(lambda: self.run_js("document.images.length && document.images[0].style.width"))
        self.assertEqual(self.run_js("document.title"), "")


if __name__ == "__main__":
    unittest.main()
