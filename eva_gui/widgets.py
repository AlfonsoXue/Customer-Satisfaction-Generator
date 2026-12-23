# -*- coding: utf-8 -*-
"""共用樣式與自繪元件(玻璃質感)。尺寸皆為邏輯像素，螢幕縮放由 Qt 處理。"""
import math
import os
import re
import time

from PySide6.QtCore import QEasingCurve, QEvent, QPointF, QPropertyAnimation, QRect, QRectF, QSize, Qt, QVariantAnimation
from PySide6.QtGui import (QColor, QFontMetrics, QIcon, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (QAbstractButton, QButtonGroup, QFrame, QGraphicsOpacityEffect, QGridLayout, QHBoxLayout, QLabel, QPushButton,
                               QSizePolicy, QStackedWidget, QWidget)

ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
INK, MUTED = "#10231B", "#4B5D55"
ACCENT, ACCENT_HOVER = "#007A30", "#00612A"
START, START_HOVER = "#D95F02", "#B54E00"          # 開始鈕用橘色，與其他綠色控制項區隔
WARN, WARN_HOVER = "#B5261E", "#8F1D17"
CAPTION = "#1F5F80"                                # Windows 11 標題列底色，與背景照片上緣相近

STYLE = f"""
* {{ font-family: "Microsoft JhengHei UI", "Microsoft JhengHei", "Noto Sans CJK TC", sans-serif; font-size: 14px; color: {INK}; }}
QScrollArea, QWidget#clear, QStackedWidget {{ background: transparent; border: none; }}
QFrame#panel {{ background: #F3F6F5; border: 1px solid #C4CBD0; border-radius: 16px; }}
QFrame#panelBody {{ background: white; border: 1px solid #E2E6E4; border-radius: 12px; }}
QFrame#setting {{ background: rgba(255, 255, 255, 190); border: 1px solid rgba(0, 60, 40, 36); border-radius: 14px; }}
QFrame#line {{ background: rgba(11, 59, 42, 36); border: none; max-height: 1px; min-height: 1px; }}
QLabel[role="title"] {{ font-size: 20px; font-weight: bold; color: white; }}
QLabel[role="onphoto"] {{ font-size: 11px; color: rgba(255, 255, 255, 200); }}
QLabel[role="page"] {{ font-size: 25px; font-weight: bold; }}
QLabel[role="heading"] {{ font-size: 17px; font-weight: bold; }}
QLabel[role="status"] {{ font-size: 19px; font-weight: bold; }}
QLabel[role="percent"] {{ font-size: 28px; font-weight: bold; color: {ACCENT}; }}
QLabel[role="bold"] {{ font-weight: bold; }}
QLabel[role="muted"] {{ font-size: 12px; color: {MUTED}; }}
QPushButton {{ background: rgba(255, 255, 255, 235); border: 1px solid #C9D3CE; border-radius: 8px; min-height: 32px; padding: 0 12px; }}
QPushButton:hover {{ background: #EDF4F0; }}
QPushButton:focus {{ border-color: {ACCENT}; }}
QPushButton:disabled {{ color: #93A09A; background: rgba(255, 255, 255, 120); }}
QPushButton[role="primary"] {{ background: {ACCENT}; border-color: {ACCENT}; color: white; font-weight: bold; }}
QPushButton[role="primary"]:hover {{ background: {ACCENT_HOVER}; }}
QPushButton[role="link"] {{ background: transparent; border: none; padding: 0; min-height: 20px; font-size: 13px; color: {ACCENT};
    font-weight: bold; }}
QPushButton[role="link"]:hover, QPushButton[role="link"]:focus {{ text-decoration: underline; }}
QPushButton[role="nav"] {{ background: transparent; border: 1px solid transparent; border-radius: 10px; color: white; font-size: 13px;
    text-align: left; padding: 0 10px; min-height: 34px; }}
QPushButton[role="nav"]:hover, QPushButton[role="nav"]:checked {{ background: rgba(255, 255, 255, 38); }}
QPushButton[role="nav"]:focus {{ border-color: rgba(255, 255, 255, 150); }}
QFrame#segments {{ background: rgba(11, 59, 42, 28); border: none; border-radius: 9px; }}
QPushButton[role="segment"] {{ border: none; min-height: 30px; max-height: 30px; padding: 0; }}
QLineEdit {{ background: white; border: 1px solid #C9D3CE; border-radius: 8px; min-height: 30px; padding: 0 8px; }}
QLineEdit:focus {{ border: 1px solid {ACCENT}; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 0; }}
QScrollBar::handle:vertical {{ background: rgba(11, 59, 42, 80); border-radius: 4px; min-height: 30px; }}
QScrollBar::handle:vertical:hover {{ background: rgba(11, 59, 42, 130); }}
QScrollBar::add-line, QScrollBar::sub-line, QScrollBar::add-page, QScrollBar::sub-page {{ background: none; height: 0; }}
QToolTip {{ background: white; border: 1px solid #C9D3CE; padding: 4px; }}
"""


def asset(name):
    return os.path.join(ASSETS, name)


def alpha(color, a):
    c = QColor(color)
    c.setAlphaF(a)
    return c


def mix(a, b, t):
    """兩色之間的漸變；t=0 為 a、t=1 為 b。"""
    a, b = QColor(a), QColor(b)
    return QColor.fromRgbF(*(x + (y - x) * t for x, y in zip(a.getRgbF(), b.getRgbF())))


# ============================ 圖示 ============================
_svg = {}


def draw_icon(painter, name, rect, color, angle=0.0):
    """在 rect 內畫出單色向量圖示(assets/<name>.svg)，任何縮放比例都清晰。"""
    key = (name, QColor(color).name())
    if key not in _svg:
        with open(asset(f"{name}.svg"), encoding="utf-8") as fh:
            _svg[key] = QSvgRenderer(fh.read().replace("currentColor", key[1]).encode())
    painter.save()
    painter.translate(rect.center())
    painter.rotate(angle)
    _svg[key].render(painter, QRectF(-rect.width() / 2, -rect.height() / 2, rect.width(), rect.height()))
    painter.restore()


def icon(name, color, size=20):
    big = QPixmap(size * 3, size * 3)
    big.fill(Qt.transparent)
    p = QPainter(big)
    draw_icon(p, name, QRectF(0, 0, size * 3, size * 3), color)
    p.end()
    return QIcon(big)


def draw_badge(p, size, circle, check, t=1.0):
    """完成徽章：圓底加圓潤的勾勾。t 由 0 到 1 為出現的過程：圓圈先彈出，勾勾再一筆畫出。"""
    grow = QEasingCurve(QEasingCurve.OutBack).valueForProgress(min(1.0, t / .5))
    if grow <= 0:
        return
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.translate(size / 2, size / 2)
    p.scale(size / 24, size / 24)                    # 以 24×24 為設計尺寸
    radius = 10.6 * grow
    shade = QLinearGradient(0, -radius, 0, radius)
    shade.setColorAt(0, QColor(circle).lighter(118))
    shade.setColorAt(1, QColor(circle))
    p.setPen(Qt.NoPen)
    p.setBrush(shade)
    p.drawEllipse(QPointF(0, 0), radius, radius)
    drawn = QEasingCurve(QEasingCurve.OutCubic).valueForProgress(max(0.0, (t - .35) / .65))
    if drawn > 0:
        start, turn, end = QPointF(-4.7, .4), QPointF(-1.4, 3.7), QPointF(5.0, -3.4)
        bend = .34                                   # 短邊約占全長三分之一
        line = QPainterPath(start)
        line.lineTo(start + (turn - start) * min(1.0, drawn / bend))
        if drawn > bend:
            line.lineTo(turn + (end - turn) * ((drawn - bend) / (1 - bend)))
        p.setPen(QPen(QColor(check), 2.7, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        p.setBrush(Qt.NoBrush)
        p.drawPath(line)
    p.restore()


def badge_icon(size, circle, check, t=1.0):
    big = QPixmap(size * 3, size * 3)
    big.fill(Qt.transparent)
    p = QPainter(big)
    draw_badge(p, size * 3, circle, check, t)
    p.end()
    return QIcon(big)


class DoneBadge(QWidget):
    """完成時出現的徽章；play() 播放出現動畫，以 on_frame 通知其他地方同步更新。"""

    def __init__(self, size, on_frame):
        super().__init__()
        self.setFixedSize(size, size)
        self._t = 0.0
        self._show = QVariantAnimation(self, startValue=0.0, endValue=1.0, duration=600)
        self._show.valueChanged.connect(self._frame)
        self._on_frame = on_frame
        self.hide()

    def _frame(self, t):
        self._t = t
        self.update()
        self._on_frame(t)

    def play(self):
        self.show()
        self._show.stop()
        self._show.start()

    def clear(self):
        self._show.stop()
        self.hide()

    def paintEvent(self, _event):
        draw_badge(QPainter(self), self.width(), ACCENT, "white", self._t)


class IconLabel(QWidget):
    def __init__(self, name, size=20, color=ACCENT):
        super().__init__()
        self._name, self._color = name, color
        self.setFixedSize(size, size)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        draw_icon(p, self._name, QRectF(self.rect()), self._color)


def picture(name, height, widget):
    """讀取圖片並縮放到指定高度(依螢幕縮放比例保持清晰)。"""
    ratio = widget.devicePixelRatioF()
    pix = QPixmap(asset(name)).scaledToHeight(round(height * ratio), Qt.SmoothTransformation)
    pix.setDevicePixelRatio(ratio)
    return pix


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


# ============================ 文字與按鈕 ============================
def label(text="", role=None, parent=None):
    lab = QLabel(text, parent)
    if role:
        lab.setProperty("role", role)
    return lab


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


class Keys:
    """按鈕共用行為：按 Enter 與按空白鍵相同；以鍵盤操作時才標示焦點外框(屬性 keys)，用滑鼠時不顯示。"""
    used = False

    def event(self, event):
        if event.type() == QEvent.KeyPress:          # 不看焦點原因：元件隱藏時 Qt 也會以「Tab」為由移動焦點
            Keys.used = True
        return super().event(event)

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            if not event.isAutoRepeat():             # 按住不放只算一次，避免連續移除多個檔案
                self.click()
        else:
            super().keyPressEvent(event)

    def mousePressEvent(self, event):
        self._mark(False)
        super().mousePressEvent(event)

    def focusInEvent(self, event):
        self._mark(Keys.used)
        super().focusInEvent(event)

    def _mark(self, used):
        Keys.used = used
        if bool(self.property("keys")) != used:
            self.setProperty("keys", used)
            self.style().unpolish(self)
            self.style().polish(self)


class Button(Keys, QPushButton):
    pass


def button(text, slot, role=None, width=None, icon_name=None):
    b = Button(text)
    b.setAutoDefault(False)
    if role:
        b.setProperty("role", role)
    if role in ("link", "nav"):
        b.setCursor(Qt.PointingHandCursor)
    if icon_name:
        b.setIcon(icon(icon_name, "#FFFFFF" if role == "nav" else ACCENT))
        b.setIconSize(QSize(18, 18))
    if width:
        b.setFixedWidth(width)
    b.clicked.connect(lambda _checked=False: slot())
    return b


def separator():
    line = QFrame()
    line.setObjectName("line")
    return line


class Segment(Button):
    """Segments 的一個選項。綠色滑塊由 Segments 畫在下層；文字被滑塊蓋到的部分才是白色，滑動途中也看得清楚。"""

    def sizeHint(self):
        return QSize(self.fontMetrics().horizontalAdvance(self.text()) + 12, 30)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        area, slider = QRectF(self.rect()), self.parent().slider.translated(-self.x(), -self.y())
        if self.underMouse() and self.isEnabled() and not self.isChecked():
            p.setPen(Qt.NoPen)
            p.setBrush(alpha("white", .45))
            p.drawRoundedRect(area.adjusted(1, 1, -1, -1), 7, 7)
        covered, bare = QPainterPath(), QPainterPath()
        covered.addRect(area.intersected(slider))
        bare.addRect(area)
        for shape, color in ((bare.subtracted(covered), INK if self.isEnabled() else "#93A09A"), (covered, "white")):
            p.setClipPath(shape)
            p.setPen(QColor(color))
            p.drawText(area, Qt.AlignCenter, self.text())
        if self.hasFocus() and self.property("keys"):
            p.setClipping(False)
            p.setPen(QPen(QColor(INK), 1.5))
            p.setBrush(Qt.NoBrush)
            p.drawRoundedRect(area.adjusted(1, 1, -1, -1), 7, 7)


class Segments(QFrame):
    """並排的單選按鈕；改選時綠色滑塊滑到新的選項。options={顯示文字: 值}。"""

    def __init__(self, options, width, on_change):
        super().__init__()
        self.setObjectName("segments")
        self.setFixedSize(width, 36)
        self.slider = QRectF()
        row = QHBoxLayout(self)
        row.setContentsMargins(3, 3, 3, 3)
        row.setSpacing(0)
        self._group, self.buttons = QButtonGroup(self), {}
        for text, value in options.items():
            b = Segment(text, self)
            b.setProperty("role", "segment")
            b.setAutoDefault(False)
            b.setCheckable(True)
            b.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            self._group.addButton(b)
            self.buttons[value] = b
            row.addWidget(b, 1)
        next(iter(self.buttons.values())).setChecked(True)
        self._slide = QVariantAnimation(self, duration=240, easingCurve=QEasingCurve.OutCubic)
        self._slide.valueChanged.connect(self._move)
        self._group.buttonToggled.connect(lambda _b, on: on and (self._go(), on_change()))

    def value(self):
        return next(v for v, b in self.buttons.items() if b.isChecked())

    def _go(self):
        """滑到目前的選項；滑動途中再改選時，由當下位置接著滑過去。"""
        goal = QRectF(self._group.checkedButton().geometry())
        self._slide.stop()
        if self.isVisible():
            self._slide.setStartValue(QRectF(self.slider))
            self._slide.setEndValue(goal)
            self._slide.start()
        else:
            self._move(goal)

    def _move(self, rect):
        self.slider = QRectF(rect)
        self.update()

    def event(self, event):
        done = super().event(event)
        if event.type() == QEvent.LayoutRequest or event.type() == QEvent.Resize:     # 選項位置確定後直接就位
            self.layout().activate()
            self._slide.stop()
            self._move(self._group.checkedButton().geometry())
        return done

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(ACCENT if self.isEnabled() else "#8DB79E"))
        p.drawRoundedRect(self.slider, 7, 7)


class SettingRow(QFrame):
    """一列設定：圖示、標題與說明、右側控制項。寬度不足時，說明改放在下方一整行。"""

    def __init__(self, icon_name, title, controls, elide=Qt.ElideRight):
        super().__init__()
        self.setObjectName("setting")
        self.description = ElidedLabel(mode=elide, role="muted")
        self._side, self._wide = QWidget(), None
        self._side.setObjectName("clear")
        row = QHBoxLayout(self._side)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        for widget in controls:
            row.addWidget(widget)
        self._grid = QGridLayout(self)
        self._grid.setContentsMargins(16, 9, 14, 9)
        self._grid.setHorizontalSpacing(12)
        self._grid.setVerticalSpacing(1)
        self._grid.setColumnStretch(1, 1)
        self._grid.addWidget(IconLabel(icon_name, 22), 0, 0, 2, 1)
        self._grid.addWidget(label(title, "bold"), 0, 1)
        self._arrange(True)

    def _arrange(self, wide):
        if wide != self._wide:
            self._wide = wide
            self._grid.addWidget(self._side, 0, 2, 2 if wide else 1, 1)
            self._grid.addWidget(self.description, 1, 1, 1, 1 if wide else 2)
            self.setFixedHeight(62 if wide else 82)

    def resizeEvent(self, event):
        self._arrange(event.size().width() - self._side.sizeHint().width() > 330)


# ============================ 背景與玻璃面板 ============================
def blurred(image, factor):
    """以縮小再放大模糊圖片；比逐點高斯模糊快很多。"""
    w, h = image.width(), image.height()
    for f in (factor / 3, factor):
        image = image.scaled(max(1, round(w / f)), max(1, round(h / f)), Qt.IgnoreAspectRatio, Qt.SmoothTransformation)\
            .scaled(w, h, Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
    return image


class Glass(QWidget):
    """玻璃面板：本身透明，外觀由 Backdrop 一次畫好。tint/strength 為面板底色與濃度。"""

    def __init__(self, tint, strength, radius=24):
        super().__init__()
        self.tint, self.strength, self.radius = tint, strength, radius


class Backdrop(QWidget):
    """整個視窗的背景：大樓照片、色調漸層，以及玻璃面板的模糊與陰影。
    合成結果會快取，只有視窗大小、縮放比例或面板位置改變時才重算，故動畫期間不必重複運算。"""

    def __init__(self):
        super().__init__()
        self.setAttribute(Qt.WA_OpaquePaintEvent)
        self._photo, self._cache, self._key, self.glass = QImage(asset("background.jpg")), None, None, []

    def _layout_key(self):
        areas = tuple((QRect(g.mapTo(self, g.rect().topLeft()), g.size()).getRect(), g.tint, g.strength) for g in self.glass
                      if g.isVisibleTo(self))
        return self.width(), self.height(), self.devicePixelRatioF(), areas

    def _compose(self, w, h, ratio, areas):
        size, full = QSize(round(w * ratio), round(h * ratio)), QRectF(0, 0, w, h)
        big = self._photo.scaled(size, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
        photo = big.copy((big.width() - size.width()) // 2, (big.height() - size.height()) // 2, size.width(), size.height())
        soft = blurred(photo, 24 * ratio)
        out = QPixmap(size)
        out.setDevicePixelRatio(ratio)
        p = QPainter(out)
        p.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        p.drawImage(full, photo)
        shade = QLinearGradient(0, 0, w, h)
        for at, color in ((0, alpha("#003B2B", .62)), (.55, alpha("#0A7A55", .30)), (1, alpha("#0B3D66", .55))):
            shade.setColorAt(at, color)
        p.fillRect(full, shade)
        quarter = QImage(max(1, w // 4), max(1, h // 4), QImage.Format_ARGB32_Premultiplied)     # 陰影以 1/4 大小計算即可
        quarter.fill(Qt.transparent)
        q = QPainter(quarter)
        q.setRenderHint(QPainter.Antialiasing)
        q.setPen(Qt.NoPen)
        q.setBrush(alpha("#00140D", .55))
        for (x, y, gw, gh), _tint, _strength in areas:
            q.drawRoundedRect(QRectF(x / 4, y / 4 + 3, gw / 4, gh / 4), 6, 6)
        q.end()
        p.drawImage(full, blurred(quarter, 9))
        for g, ((x, y, gw, gh), tint, strength) in zip([g for g in self.glass if g.isVisibleTo(self)], areas):
            area, shape = QRectF(x, y, gw, gh), QPainterPath()
            shape.addRoundedRect(area, g.radius, g.radius)
            p.save()
            p.setClipPath(shape)
            p.drawImage(full, soft)
            p.fillRect(area, alpha(tint, strength))
            p.restore()
            p.setPen(QPen(QColor(255, 255, 255, 190 if QColor(tint).lightness() > 128 else 90), 1.2))
            p.setBrush(Qt.NoBrush)
            p.drawRoundedRect(area.adjusted(.6, .6, -.6, -.6), g.radius, g.radius)
        p.end()
        return out

    def paintEvent(self, event):
        key = self._layout_key()
        if key != self._key:
            self._cache, self._key = self._compose(*key), key
            if event.rect() != self.rect():
                self.update()
        ratio = self.devicePixelRatioF()
        r = QRectF(event.rect())
        QPainter(self).drawPixmap(r, self._cache, QRectF(r.x() * ratio, r.y() * ratio, r.width() * ratio, r.height() * ratio))


class Pages(QStackedWidget):
    """切換頁面時淡入。"""

    def go(self, index):
        if index == self.currentIndex():
            return
        self.setCurrentIndex(index)
        page = self.currentWidget()
        effect = QGraphicsOpacityEffect(page)
        page.setGraphicsEffect(effect)
        fade = QPropertyAnimation(effect, b"opacity", effect)      # 隨 effect 一起清除
        fade.setDuration(180)
        fade.setStartValue(0.0)
        fade.setEndValue(1.0)
        fade.finished.connect(lambda: page.graphicsEffect() is effect and page.setGraphicsEffect(None))
        fade.start()


# ============================ 步驟 ============================
class Step(Keys, QAbstractButton):
    """左側的一個步驟：編號圓圈、標題與說明。state：todo / now / done。"""

    def __init__(self, number, title, slot, last=False):
        super().__init__()
        self._number, self._title, self._last = number, title, last
        self.state, self.text_, self.busy = "todo", "", False
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setMinimumHeight(60)                    # 視窗很矮時縮短步驟之間的連接線
        self.setMaximumHeight(68 if last else 92)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self.setText(title)
        self.clicked.connect(lambda _c=False: slot())

    def show_state(self, state, text, busy=False):
        if (state, text, busy) != (self.state, self.text_, self.busy) or busy:
            self.state, self.text_, self.busy = state, text, busy
            self.setAccessibleDescription(text)
            self.update()

    def sizeHint(self):
        return QSize(200, self.maximumHeight())

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        white, circle = QColor("white"), QRectF(12, 12, 36, 36)
        focused = self.hasFocus() and self.property("keys")
        if self.underMouse() or focused:
            p.setPen(QPen(alpha("white", .55)) if focused else Qt.NoPen)
            p.setBrush(alpha("white", .10))
            p.drawRoundedRect(QRectF(1, 2, self.width() - 2, 58), 12, 12)
        if not self._last:
            p.setPen(Qt.NoPen)
            p.setBrush(alpha("white", .8 if self.state == "done" else .3))
            p.drawRect(QRectF(29, 54, 2, self.height() - 52))
        solid = self.state != "todo"
        p.setPen(QPen(alpha("white", .6), 1.2))
        p.setBrush(white if solid else alpha("white", .15))
        p.drawEllipse(circle)
        if self.busy:
            p.setPen(QPen(QColor(START), 3, Qt.SolidLine, Qt.RoundCap))
            p.setBrush(Qt.NoBrush)
            p.drawArc(circle.adjusted(-1, -1, 1, 1), round(-time.monotonic() * 220 % 360 * 16), 100 * 16)
        font = self.font()
        if self.state == "done":
            draw_icon(p, "check", QRectF(21, 21, 18, 18), ACCENT)
        else:
            font.setPixelSize(15)
            font.setBold(True)
            p.setFont(font)
            p.setPen(QColor(ACCENT) if solid else white)
            p.drawText(circle, Qt.AlignCenter, str(self._number))
        font.setPixelSize(16)
        font.setBold(self.state == "now")
        p.setFont(font)
        p.setPen(white)
        p.drawText(QRectF(62, 7, self.width() - 66, 26), Qt.AlignVCenter, self._title)
        font.setPixelSize(12)
        font.setBold(False)
        p.setFont(font)
        p.setPen(alpha("white", .82))
        text = QFontMetrics(font).elidedText(self.text_, Qt.ElideRight, self.width() - 68)
        p.drawText(QRectF(62, 31, self.width() - 66, 22), Qt.AlignVCenter, text)


# ============================ 檔案方塊 ============================
MONTH = re.compile(r"(?:(?<![A-Z])|(?<=DataExport))(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[ _-]?(20\d\d)(?!\d)", re.I)


class Tile(QWidget):
    """一個資料檔。state：idle / active(讀取中) / done / failed。檔名含月份時以月份為標題。"""
    GAP, WIDTH, HEIGHT = 12, 156, 64

    def __init__(self, info, on_remove, parent):
        super().__init__(parent)
        self.path, self.state, self._fill = info["path"], "idle", 0.0
        self.remove_btn = Button("", self)
        self.remove_btn.setStyleSheet("QPushButton { background: transparent; border: 1px solid transparent; border-radius: 11px;"
                                      " min-height: 20px; padding: 0; } QPushButton:hover { background: rgba(181, 38, 30, 40); }"
                                      f"QPushButton:focus {{ border-color: {ACCENT}; }}")
        self.remove_btn.setFixedSize(24, 24)
        self.remove_btn.setCursor(Qt.PointingHandCursor)
        self.remove_btn.clicked.connect(lambda _c=False: on_remove(self.path))
        self._fade = QVariantAnimation(self, duration=280)
        self._fade.valueChanged.connect(self._faded)
        self._show_remove_icon()
        self.set_info(info)

    def set_info(self, info):
        found = MONTH.search(info["name"])
        self.title, self.size_text = f"{found[1].upper()} {found[2]}" if found else os.path.splitext(info["name"])[0], info["size_text"]
        self.setToolTip(info["name"])
        self.remove_btn.setAccessibleName(f"移除 {info['name']}")
        self.update()

    def set_state(self, state):
        if state == self.state:
            return
        full = {"done", "failed"}
        if (state in full) != (self.state in full):
            self._fade.stop()
            self._fade.setStartValue(self._fill)
            self._fade.setEndValue(1.0 if state in full else 0.0)
            self._fade.start()
        if state in full:
            self._color = QColor(ACCENT if state == "done" else WARN)
        self.state = state
        self._show_remove_icon()
        self.update()

    def _show_remove_icon(self):
        self.remove_btn.setIcon(icon("x", "#FFFFFF" if self.state in ("done", "failed") else MUTED, 14))

    def _faded(self, value):
        self._fill = value
        self.update()

    def resizeEvent(self, _event):
        self.remove_btn.move(self.width() - 32, (self.height() - 24) // 2)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        t = self._fill
        p.setBrush(mix(alpha("white", .76), alpha(self._color, .94), t) if t else alpha("white", .76))
        p.setPen(QPen(QColor(START), 2) if self.state == "active" else QPen(alpha("#003C28", .16 * (1 - t)), 1))
        p.drawRoundedRect(QRectF(self.rect()).adjusted(1, 1, -1, -1), 14, 14)
        mark = 0 if self.state == "idle" else 24            # 狀態圖示；可移除時位於 ✕ 的左側
        right = self.width() - (34 if not self.remove_btn.isHidden() else 12)
        font, room = self.font(), right - mark - 18
        font.setPixelSize(15)
        font.setBold(True)
        p.setFont(font)
        p.setPen(mix(INK, "white", t))
        p.drawText(QRectF(16, 9, room, 26), Qt.AlignVCenter, QFontMetrics(font).elidedText(self.title, Qt.ElideMiddle, room))
        font.setPixelSize(11)
        font.setBold(False)
        p.setFont(font)
        p.setPen(mix(MUTED, "#E9F5EE", t))
        p.drawText(QRectF(16, 33, room, 20), Qt.AlignVCenter, {"active": "讀取中…", "failed": "讀取失敗"}.get(self.state, self.size_text))
        spot = QRectF(right - 20, (self.height() - 20) / 2, 20, 20)
        if self.state == "active":
            draw_icon(p, "loader", spot, START, time.monotonic() * 360 % 360)
        elif self.state in ("done", "failed"):
            draw_icon(p, "check" if self.state == "done" else "alert", spot, "white")


class TileGrid(QWidget):
    """檔案方塊依寬度自動排列。"""

    def __init__(self):
        super().__init__()
        self.setObjectName("clear")
        self.tiles = []

    def show_files(self, files, on_remove):
        """更新清單；沿用原有方塊，故捲動位置與焦點不會跳動。"""
        old = {t.path: t for t in self.tiles}
        self.tiles = []
        for info in files:
            tile = old.pop(info["path"], None)
            if tile is None:
                tile = Tile(info, on_remove, self)
                tile.show()
            tile.set_info(info)
            self.tiles.append(tile)
        focused = next((t for t in old.values() if t.remove_btn.hasFocus()), None)
        self.arrange()
        if focused is not None and self.tiles:       # 移除後焦點移到遞補上來的方塊
            under = next((t for t in self.tiles if t.geometry() == focused.geometry()), self.tiles[-1])
            under.remove_btn.setFocus()
        for tile in old.values():
            tile.hide()
            tile.deleteLater()
        self.update()                                # 空白提示的顯示與否取決於清單，須整塊重畫

    def arrange(self):
        gap = Tile.GAP
        columns = max(1, (self.width() + gap) // (Tile.WIDTH + gap))
        w = (self.width() - gap * (columns - 1)) / columns
        for i, tile in enumerate(self.tiles):
            r, c = divmod(i, columns)
            left = round(c * (w + gap))
            tile.setGeometry(left, r * (Tile.HEIGHT + gap), round(c * (w + gap) + w) - left, Tile.HEIGHT)
        self.setMinimumHeight(max(0, math.ceil(len(self.tiles) / columns) * (Tile.HEIGHT + gap) - gap))

    def resizeEvent(self, _event):
        self.arrange()

    def paintEvent(self, _event):
        if not self.tiles:
            p = QPainter(self)
            p.setPen(QPen(alpha("#003C28", .35), 1.5, Qt.DashLine))
            p.setRenderHint(QPainter.Antialiasing)
            box = QRectF(self.rect()).adjusted(1, 1, -1, -1)
            box.setHeight(min(box.height(), 180))
            p.setBrush(alpha("white", .35))
            p.drawRoundedRect(box, 14, 14)
            draw_icon(p, "file", QRectF(box.center() + QPointF(-16, -36), QSize(32, 32)), ACCENT)
            p.setPen(QColor(MUTED))
            p.drawText(box.adjusted(0, 40, 0, 0), Qt.AlignCenter, "請新增要匯入的 DataExport*.xlsx，可一次選取多個")


# ============================ 進度條 ============================
class ProgressBar(QWidget):
    """進度條；執行中有流光由左向右掃過，表示程式仍在運作。"""

    def __init__(self):
        super().__init__()
        self.setFixedHeight(12)
        self.value, self.color, self.moving = 0.0, ACCENT, False

    def show_state(self, value, color=ACCENT, moving=False):
        if moving or (value, color, moving) != (self.value, self.color, self.moving):
            self.value, self.color, self.moving = value, color, moving
            self.update()

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(Qt.NoPen)
        w, h = self.width(), self.height()
        p.setBrush(alpha("#0B3B2A", .13))
        p.drawRoundedRect(QRectF(0, 0, w, h), h / 2, h / 2)
        if self.value <= 0:
            return
        filled = QRectF(0, 0, max(h, w * min(1.0, self.value)), h)
        paint = QLinearGradient(0, 0, w, 0)
        paint.setColorAt(0, QColor("#00602F") if self.color == ACCENT else QColor(self.color))
        paint.setColorAt(1, QColor("#1FC57A") if self.color == ACCENT else QColor(self.color))
        p.setBrush(paint)
        p.drawRoundedRect(filled, h / 2, h / 2)
        if self.moving:
            shape = QPainterPath()
            shape.addRoundedRect(filled, h / 2, h / 2)
            p.setClipPath(shape)
            x = (time.monotonic() * 0.6 % 1) * (filled.width() + 180) - 90
            glow = QLinearGradient(x - 90, 0, x + 90, 0)
            for at, a in ((0, 0), (.5, .75), (1, 0)):
                glow.setColorAt(at, alpha("#D6FFE9", a))
            p.fillRect(QRectF(x - 90, 0, 180, h), glow)
