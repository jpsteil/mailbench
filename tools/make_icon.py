"""Make the files of Mailbench's icon, which matches the ones of SQLBench and OdooBench.

Needs PySide6, Pillow and the Inter font. Run it from the main folder: python tools/make_icon.py
"""

from pathlib import Path

from PIL import Image, ImageChops, ImageFilter
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QBrush, QColor, QFont, QGuiApplication, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QTransform
)

RESOURCES = Path(__file__).resolve().parent.parent / "mailbench" / "resources"
# Background, envelope from light to dark, and the lines on the page
COLORS = ("#5c3a2a", "#24110b", "#ffd05c", "#ff8f1f", "#cc4708", "#7d5c4c")
SIZE = 1024  # Everything is drawn on 1000 x 1000 units
SMALL = 48  # Up to this size, the name is left out as it can't be read

app = QGuiApplication([])


def rounded(x, y, width, height, radius):
    path = QPainterPath()
    path.addRoundedRect(QRectF(x, y, width, height), radius, radius)
    return path


def polygon(*points, close=True):
    path = QPainterPath(QPointF(*points[0]))
    for point in points[1:]:
        path.lineTo(*point)
    if close:
        path.closeSubpath()
    return path


def gradient(x1, y1, x2, y2, *colors):
    result = QLinearGradient(x1, y1, x2, y2)
    for i, color in enumerate(colors):
        result.setColorAt(i / (len(colors) - 1), QColor(color))
    return QBrush(result)


def faded(color, alpha):
    color = QColor(color)
    color.setAlphaF(alpha)
    return color


def paint(draw):
    image = QImage(SIZE, SIZE, QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(0)
    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.scale(SIZE / 1000, SIZE / 1000)
    draw(painter)
    painter.end()
    image = image.convertToFormat(QImage.Format.Format_RGBA8888)
    return Image.frombytes("RGBA", (SIZE, SIZE), bytes(image.constBits()))


class Canvas:
    def __init__(self):
        self.image = Image.new("RGBA", (SIZE, SIZE))

    def fill(self, path, brush, inside=None, blur=0, move=(0, 0), outline=0):
        """Add a shape, only the part inside another one if given."""
        def draw(painter):
            painter.translate(*move)
            if outline:
                painter.strokePath(path, QPen(brush, outline))
            else:
                painter.fillPath(path, brush)

        layer = paint(draw)
        if blur:
            layer = layer.filter(ImageFilter.GaussianBlur(blur))
        if inside:
            area = paint(lambda painter: painter.fillPath(inside, QColor("white")))
            layer.putalpha(ImageChops.multiply(layer.getchannel("A"), area.getchannel("A")))
        self.image = Image.alpha_composite(self.image, layer)


def draw_icon(with_name):
    back_light, back_dark, light, middle, dark, ink = COLORS
    canvas = Canvas()
    square = rounded(20, 20, 960, 960, 215)
    canvas.fill(square, gradient(100, 0, 700, 1000, back_light, back_dark))
    top = 0 if with_name else 95

    # The page
    x, y, width, height, corner = 430, 125 + top, 440, 520, 125
    right, bottom = x + width, y + height
    page = polygon((x + 45, y), (right - corner, y), (right, y + corner), (right, bottom - 40), close=False)
    page.quadTo(right, bottom, right - 40, bottom)
    page.lineTo(x + 40, bottom)
    page.quadTo(x, bottom, x, bottom - 40)
    page.lineTo(x, y + 45)
    page.quadTo(x, y, x + 45, y)
    canvas.fill(page, faded("black", 0.55), square, 22, (6, 20))
    canvas.fill(page, gradient(x, y, right, bottom, "#ffffff", "#f1f3f9", "#c3cbdd"))
    fold = polygon((right - corner, y), (right, y + corner), (right - corner + 34, y + corner), close=False)
    fold.quadTo(right - corner, y + corner, right - corner, y + corner - 34)
    fold.closeSubpath()
    canvas.fill(fold, faded("#3a4766", 0.5), page, 7, (-8, 12))
    canvas.fill(fold, gradient(right - corner, y + corner, right - 30, y + 30, "#ffffff", "#dfe4ef"))
    lines = QPainterPath()
    for start, line_y, end in ((495, 88, right - corner - 30), (495, 155, right - 55), (740, 222, right - 55),
                               (740, 289, right - 55), (740, 356, right - 55), (740, 423, right - 55)):
        lines.addPath(rounded(start, y + line_y, end - start, 22, 11))
    canvas.fill(lines, QColor(ink))

    # The envelope: the sides, the bottom and then the flap
    x, y, width, height = 108, 315 + top, 584, 375
    right, bottom, center = x + width, y + height, x + width / 2
    envelope = rounded(x, y, width, height, 44)
    canvas.fill(envelope, faded("black", 0.62), square, 26, (8, 26))
    canvas.fill(envelope, gradient(x, y, right, bottom, middle, dark))
    canvas.fill(polygon((x, y), (center - 10, y + 210), (x, bottom)),
                gradient(x, y, center, y + 100, light, middle), envelope)
    canvas.fill(polygon((right, y), (center + 10, y + 210), (right, bottom)),
                gradient(center, y, right, bottom, middle, dark), envelope)
    base = polygon((x - 10, bottom + 8), (center - 45, y + 190), close=False)
    base.quadTo(center, y + 158, center + 45, y + 190)
    base.lineTo(right + 10, bottom + 8)
    base.closeSubpath()
    canvas.fill(base, faded("black", 0.35), envelope, 10, (0, -6))
    canvas.fill(base, gradient(x, y + 200, right, bottom, light, middle, dark), envelope)
    canvas.fill(base, faded("white", 0.38), envelope, outline=5)
    edge = polygon((x, y + 34), (center - 48, y + 238), close=False)
    edge.quadTo(center, y + 275, center + 48, y + 238)
    edge.lineTo(right, y + 34)
    flap = QPainterPath(edge)
    flap.lineTo(right, y - 4)
    flap.lineTo(x, y - 4)
    flap.closeSubpath()
    canvas.fill(flap, faded("black", 0.5), envelope, 14, (0, 18))
    canvas.fill(flap, gradient(x + 80, y, right - 40, y + 220, light, middle), envelope)
    canvas.fill(edge, faded("white", 0.55), envelope, outline=7)
    canvas.fill(polygon((x, y), (right, y), (right, y + 7), (x, y + 7)), faded("white", 0.45), envelope, 2)

    if with_name:
        font = QFont("Inter")
        font.setWeight(QFont.Weight.DemiBold)
        font.setPixelSize(170)
        font.setLetterSpacing(QFont.SpacingType.PercentageSpacing, 96)
        name = QPainterPath()
        name.addText(0, 0, font, "MailBench")
        scale = 800 / name.boundingRect().width()
        name = QTransform(scale, 0, 0, scale, 100 - name.boundingRect().x() * scale, 868).map(name)
        canvas.fill(name, faded("black", 0.45), blur=8, move=(0, 8))
        canvas.fill(name, gradient(0, 740, 0, 880, "#ffffff", "#e4e8f1"))
    return canvas.image


def main():
    with_name, without_name = draw_icon(True), draw_icon(False)

    def at(size, scale=1.0):
        source = without_name if size <= SMALL else with_name
        inner = round(size * scale)
        image = Image.new("RGBA", (size, size))
        image.paste(source.resize((inner, inner), Image.LANCZOS), ((size - inner) // 2,) * 2)
        return image

    for size in (16, 24, 32, 48, 64, 128, 256, 512):  # Linux
        at(size).save(RESOURCES / f"mailbench-{size}.png", optimize=True)
    sizes = (16, 24, 32, 48, 64, 256)  # Windows
    at(256).save(RESOURCES / "mailbench.ico", sizes=[(size, size) for size in sizes],
                 append_images=[at(size) for size in sizes[:-1]])
    # macOS icons have a wider margin
    at(1024, 824 / 960).save(RESOURCES / "mailbench.icns",
                             append_images=[at(size, 824 / 960) for size in (16, 32, 64, 128, 256, 512)])


if __name__ == "__main__":
    main()
