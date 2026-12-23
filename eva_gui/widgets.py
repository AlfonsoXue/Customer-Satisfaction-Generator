# -*- coding: utf-8 -*-
"""共用樣式與自繪元件。尺寸皆為邏輯像素，螢幕縮放由 Qt 處理。"""
import os
import time

from PySide6.QtCore import QEvent, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (QButtonGroup, QFrame, QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout,
                               QWidget)

ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
WATERMARK_OPACITY = 0.20       # 背景照片的濃淡(0=看不見、1=原圖)
CARD_OPACITY = 0.70            # 卡片白底的不透明度；越小越能看見背景照片

BG, INK, MUTED, LINE = "#F3F3F3", "#1B1B1B", "#5F5F5F", "#D3D9DE"
ACCENT, ACCENT_HOVER = "#007A30", "#00612A"
START, START_HOVER = "#D95F02", "#B54E00"          # 開始鈕用橘色，與其他綠色控制項區隔
WARN, WARN_HOVER = "#B5261E", "#8F1D17"
PAUSE, PAUSE_HOVER = "#5C6670", "#454D55"

STYLE = f"""
* {{ font-family: "Microsoft JhengHei UI", "Microsoft JhengHei", "Noto Sans CJK TC", sans-serif; font-size: 14px; color: {INK}; }}
QScrollArea, QWidget#page, QWidget#clear {{ background: transparent; border: none; }}
QFrame#card {{ background: rgba(255, 255, 255, {round(CARD_OPACITY * 255)}); border: 1px solid {LINE}; border-radius: 8px; }}
QFrame#panel {{ background: {BG}; border: 1px solid #C4CBD0; border-radius: 8px; }}
QFrame#panelBody {{ background: white; border: 1px solid #E2E2E2; border-radius: 8px; }}
QFrame#line {{ background: {LINE}; border: none; max-height: 1px; min-height: 1px; }}
QLabel[role="title"] {{ font-size: 22px; font-weight: bold; }}
QLabel[role="heading"] {{ font-size: 16px; font-weight: bold; }}
QLabel[role="bold"] {{ font-weight: bold; }}
QLabel[role="muted"] {{ font-size: 12px; color: {MUTED}; }}
QPushButton {{ background: #FDFDFD; border: 1px solid #D0D0D0; border-radius: 4px; min-height: 32px; padding: 0 12px; }}
QPushButton:hover {{ background: #F0F0F0; }}
QPushButton:focus {{ border-color: {ACCENT}; }}
QPushButton:disabled {{ color: #A0A5A9; background: #F6F7F7; }}
QPushButton[role="primary"] {{ background: {ACCENT}; border-color: {ACCENT}; color: white; font-weight: bold; }}
QPushButton[role="primary"]:hover {{ background: {ACCENT_HOVER}; }}
QPushButton[role="link"] {{ background: transparent; border: none; padding: 0; min-height: 18px; font-size: 12px; color: {MUTED}; }}
QPushButton[role="link"]:hover, QPushButton[role="link"]:focus {{ text-decoration: underline; }}
QPushButton[role="link"][accent="true"] {{ color: {ACCENT}; }}
QPushButton[role="remove"] {{ background: transparent; border: none; padding: 0; color: {MUTED}; }}
QPushButton[role="remove"]:hover {{ color: {WARN}; }}
QPushButton[role="remove"]:disabled {{ color: #B8BEC2; }}
QFrame#segments {{ background: #E6E6E6; border: none; border-radius: 5px; }}
QPushButton[role="segment"] {{ background: transparent; border: none; min-height: 30px; padding: 0 6px; }}
QPushButton[role="segment"]:hover {{ background: #DADADA; }}
QPushButton[role="segment"]:checked {{ background: {ACCENT}; color: white; }}
QPushButton[role="segment"]:checked:disabled {{ background: #8DB79E; color: white; }}
QPushButton[role="segment"]:focus {{ border: 1px solid {ACCENT_HOVER}; }}
QLineEdit {{ background: white; border: 1px solid #CFCFCF; border-radius: 4px; min-height: 30px; padding: 0 8px; }}
QLineEdit:focus {{ border: 1px solid {ACCENT}; }}
QPlainTextEdit {{ background: #FAFAFA; border: 1px solid #E2E2E2; border-radius: 4px; font-size: 12px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
QScrollBar::handle:vertical {{ background: #B9C0C5; border-radius: 4px; min-height: 30px; }}
QScrollBar::handle:vertical:hover {{ background: #98A1A7; }}
QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ background: none; height: 0; }}
"""


def asset(name):
    return os.path.join(ASSETS, name)


def picture(name, height, widget):
    """讀取圖片並縮放到指定高度(依螢幕縮放比例保持清晰)。"""
    ratio = widget.devicePixelRatioF()
    pix = QPixmap(asset(name)).scaledToHeight(round(height * ratio), Qt.SmoothTransformation)
    pix.setDevicePixelRatio(ratio)
    return pix


def label(text="", role=None, parent=None):
    lab = QLabel(text, parent)
    if role:
        lab.setProperty("role", role)
    return lab


class ImageLabel(QLabel):
    """顯示 assets 內的圖片；視窗移到縮放比例不同的螢幕時重新產生，保持清晰。"""

    def __init__(self, name, height, parent):
        super().__init__(parent)
        self._name, self._height = name, height
        self.setPixmap(picture(name, height, parent))

    def event(self, event):
        if event.type() == QEvent.DevicePixelRatioChange:
            self.setPixmap(picture(self._name, self._height, self))
        return super().event(event)


class Button(QPushButton):
    """焦點在按鈕上時，按 Enter 與按空白鍵相同。"""

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.click()
        else:
            super().keyPressEvent(event)


def button(text, slot, role=None, width=None):
    b = Button(text)
    b.setAutoDefault(False)
    if role:
        b.setProperty("role", role)
    if role in ("link", "remove"):
        b.setCursor(Qt.PointingHandCursor)
    if width:
        b.setFixedWidth(width)
    b.clicked.connect(lambda _checked=False: slot())
    return b


def separator():
    line = QFrame()
    line.setObjectName("line")
    return line


class ElidedLabel(QLabel):
    """空間不足時以「…」省略；滑鼠停留可看完整文字。"""

    def __init__(self, text="", mode=Qt.ElideRight, role=None):
        super().__init__(text)
        self._mode = mode
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        if role:
            self.setProperty("role", role)

    def paintEvent(self, _event):
        shown = self.fontMetrics().elidedText(self.text(), self._mode, self.width())
        self.setToolTip(self.text() if shown != self.text() else "")
        painter = QPainter(self)
        painter.setPen(self.palette().color(self.foregroundRole()))
        painter.drawText(self.rect(), int(self.alignment()), shown)


class Backdrop(QWidget):
    """整個視窗的背景：照片等比放大填滿(以建築上的 EVA AIR 字樣為中心裁切)後淡化。"""

    def __init__(self):
        super().__init__()
        self._photo, self._cache = QPixmap(asset("background.jpg")), None

    def paintEvent(self, _event):
        ratio = self.devicePixelRatioF()
        size = QSize(round(self.width() * ratio), round(self.height() * ratio))
        if self._cache is None or self._cache.size() != size:
            big = self._photo.scaled(size, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
            left = min(max(0, round(big.width() * 0.64 - size.width() / 2)), big.width() - size.width())
            self._cache = QPixmap(size)
            self._cache.fill(QColor(BG))
            p = QPainter(self._cache)
            p.setOpacity(WATERMARK_OPACITY)
            p.drawPixmap(-left, -(big.height() - size.height()) // 2, big)
            p.end()
        QPainter(self).drawPixmap(self.rect(), self._cache)


class Card(QFrame):
    def __init__(self):
        super().__init__()
        self.setObjectName("card")


class SettingCard(Card):
    """一列設定：圖示、標題與說明、右側控制項。"""

    def __init__(self, icon, title, controls, parent, elide=Qt.ElideRight):
        super().__init__()
        self.setFixedHeight(60)
        row = QHBoxLayout(self)
        row.setContentsMargins(16, 0, 16, 0)
        row.setSpacing(8)
        row.addWidget(ImageLabel(icon, 20, parent))
        texts = QVBoxLayout()
        texts.setContentsMargins(6, 9, 0, 9)
        texts.setSpacing(1)
        texts.addWidget(label(title, "bold"))
        self.description = ElidedLabel(mode=elide, role="muted")
        texts.addWidget(self.description)
        row.addLayout(texts, 1)
        for widget in controls:
            row.addWidget(widget)


class Segments(QFrame):
    """並排的單選按鈕。options={顯示文字: 值}。"""

    def __init__(self, options, width, on_change):
        super().__init__()
        self.setObjectName("segments")
        self.setFixedSize(width, 34)
        row = QHBoxLayout(self)
        row.setContentsMargins(2, 2, 2, 2)
        row.setSpacing(0)
        self._group, self.buttons = QButtonGroup(self), {}
        for text, value in options.items():
            b = Button(text)
            b.setAutoDefault(False)
            b.setProperty("role", "segment")
            b.setCheckable(True)
            b.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            self._group.addButton(b)
            self.buttons[value] = b
            row.addWidget(b, 1)
        next(iter(self.buttons.values())).setChecked(True)
        self._group.buttonToggled.connect(lambda _b, on: on and on_change())

    def value(self):
        return next(v for v, b in self.buttons.items() if b.isChecked())

    def select(self, value):
        self.buttons[value].setChecked(True)


class ProgressBar(QWidget):
    """進度條；執行中有流光由左向右掃過，表示程式仍在運作。"""

    def __init__(self):
        super().__init__()
        self.setFixedHeight(8)
        self.value, self.color, self.moving = 0.0, ACCENT, False

    def show_state(self, value, color=ACCENT, moving=False):
        self.value, self.color, self.moving = value, color, moving
        self.update()

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        w, h = self.width(), 6

        def bar(a, b, color):
            if b > a:
                p.setBrush(QColor(color))
                p.drawRoundedRect(QRectF(a, 1, max(b - a, h), h), h / 2, h / 2)
        bar(0, w, "#DDE1E4")
        filled = w * min(1.0, self.value)
        if filled > 0:
            bar(0, filled, self.color)
        if self.moving:
            glow = (time.monotonic() * 0.45 % 1) * (w + 90) - 90
            bar(max(0, glow), min(filled, glow + 90), "#4FB878")


class Spinner(QWidget):
    """轉圈動畫(Windows 11 樣式)。"""

    def __init__(self):
        super().__init__()
        self.setFixedSize(20, 20)

    def paintEvent(self, _event):
        now = time.monotonic()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(QColor(ACCENT), 2.5, Qt.SolidLine, Qt.RoundCap))
        p.drawArc(QRectF(2, 2, 16, 16), round(-now * 300 % 360 * 16), round((100 + 60 * abs(now * 0.8 % 2 - 1)) * 16))
