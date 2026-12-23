# -*- coding: utf-8 -*-
"""處理記錄：代碼瀑布背景，新的記錄由亂碼逐字解碼成文字。
效果只是畫面上的覆蓋，文件內容一直是完整的原文，可隨時選取、複製與捲動；看不見時完全停止運算。"""
import random
import time

from PySide6.QtCore import QEvent, QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QPainter, QPixmap, QSyntaxHighlighter, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import QPlainTextEdit

GLYPHS = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン0123456789+=*:<>"
BACK, TEXT, WARNING, ERROR = "#020A06", "#B4FFCB", "#FFD166", "#FF8A80"
SHADES = ["#E9FFF0", "#7DFFA8", "#2BE36B", "#1FB955", "#178F42", "#0F6930", "#094620", "#052B14"]     # 由最前端到尾端
CELL = 16                                          # 一個代碼字的大小
DECODE, STAGGER, SPREAD = 0.45, 0.04, 0.6          # 一行解碼的秒數、相鄰兩行的間隔、全部開始解碼的期限


class Colours(QSyntaxHighlighter):
    """提醒為黃色、錯誤為紅色。"""

    def highlightBlock(self, text):
        color = ERROR if text.startswith(("[錯誤]", "[程式錯誤]")) else WARNING if "⚠" in text else None
        if color:
            form = QTextCharFormat()
            form.setForeground(QColor(color))
            self.setFormat(0, len(text), form)


class Rain:
    """代碼瀑布：每一欄一道由上往下的代碼，最前端最亮、往上漸暗。"""

    def __init__(self):
        self.columns, self.rows, self.drops, self.cells, self._sheet = 0, 0, [], [], (None, None)

    def resize(self, width, height):
        columns, rows = width // CELL + 1, height // CELL + 1
        while len(self.drops) < columns:
            self.drops.append(self._drop(random.uniform(-rows, rows)))
            self.cells.append([])
        for cells in self.cells:
            cells.extend(random.randrange(len(GLYPHS)) for _ in range(rows - len(cells)))
        self.columns, self.rows = columns, rows

    def _drop(self, head):
        return [head, random.uniform(5, 17), random.randint(10, 30)]           # 最前端位置、每秒格數、長度

    def advance(self, seconds):
        for i in range(self.columns):
            drop = self.drops[i]
            drop[0] += drop[1] * seconds
            if drop[0] - drop[2] > self.rows:
                self.drops[i] = self._drop(random.uniform(-10, 0))
        for _ in range(self.columns // 3):                                      # 少數字會隨機變換
            random.choice(self.cells)[random.randrange(self.rows)] = random.randrange(len(GLYPHS))

    def sheet(self, ratio):
        """預先畫好所有代碼字(左右相反，與電影相同)，每格只需貼圖。"""
        if self._sheet[0] != ratio:
            pix = QPixmap(round(CELL * len(GLYPHS) * ratio), round(CELL * len(SHADES) * ratio))
            pix.setDevicePixelRatio(ratio)
            pix.fill(Qt.transparent)
            p = QPainter(pix)
            font = QFont("Microsoft JhengHei UI")
            font.setPixelSize(CELL - 2)
            font.setBold(True)
            p.setFont(font)
            for y, shade in enumerate(SHADES):
                p.setPen(QColor(shade))
                for x, glyph in enumerate(GLYPHS):
                    p.save()
                    p.translate((x + 1) * CELL, y * CELL)
                    p.scale(-1, 1)
                    p.drawText(QRectF(0, 0, CELL, CELL), Qt.AlignCenter, glyph)
                    p.restore()
            p.end()
            self._sheet = ratio, pix
        return self._sheet[1]

    def glyph(self, p, x, y, index, shade, ratio):
        size = CELL * ratio
        p.drawPixmap(QRectF(x, y, CELL, CELL), self.sheet(ratio), QRectF(index * size, shade * size, size, size))

    def paint(self, p, ratio):
        for i in range(self.columns):
            head, _speed, length = self.drops[i]
            head, cells = int(head), self.cells[i]
            for row in range(max(0, head - length + 1), min(self.rows, head + 1)):
                shade = 0 if row == head else 1 + (head - row) * (len(SHADES) - 1) // length
                self.glyph(p, i * CELL, row * CELL, cells[row], shade, ratio)


class MatrixLog(QPlainTextEdit):
    def __init__(self):
        super().__init__(readOnly=True)
        self.setObjectName("matrix")
        self.setStyleSheet(f"QPlainTextEdit#matrix {{ background: {BACK}; color: {TEXT}; border: 1px solid #0F6930; border-radius: 12px;"
                           " font-size: 13px; padding: 6px; selection-background-color: #1FB955; selection-color: #00140A; }"
                           "QScrollBar::handle:vertical { background: #178F42; } QScrollBar::handle:vertical:hover { background: #2BE36B; }")
        self.viewport().setAttribute(Qt.WA_OpaquePaintEvent)                 # 自行塗滿底色，後方的大樓照片不必跟著重畫
        self.rain, self._starts, self._beat = Rain(), {}, 0.0                # _starts：{行號: 開始解碼的時間}
        self._colours = Colours(self.document())
        self.timer = QTimer(self, interval=40, timeout=self._tick)
        self.verticalScrollBar().valueChanged.connect(lambda _v: self.viewport().update())

    def append_log(self, text):
        bar = self.verticalScrollBar()
        follow = bar.value() >= bar.maximum()        # 使用者往上捲看舊記錄時不拉回最底
        cursor = QTextCursor(self.document())        # 另用游標，不影響使用者選取的文字
        cursor.movePosition(QTextCursor.End)
        first = cursor.blockNumber() + (not cursor.atBlockStart())           # 已顯示一半的行不重新解碼
        cursor.insertText(text)
        if follow:
            bar.setValue(bar.maximum())
        if self.isVisible():
            self._decode(range(first, self.blockCount()))

    def _decode(self, numbers):
        now = time.monotonic()
        numbers = [n for n in numbers if n not in self._starts]
        gap = min(STAGGER, SPREAD / max(1, len(numbers)))
        self._starts.update((n, now + i * gap) for i, n in enumerate(numbers))

    def _visible_blocks(self):
        block, bottom = self.firstVisibleBlock(), self.viewport().height()
        while block.isValid():
            area = self.blockBoundingGeometry(block).translated(self.contentOffset())
            if area.top() > bottom:
                return
            yield block, area
            block = block.next()

    def _tick(self):
        now = time.monotonic()
        self.rain.advance(min(0.2, now - self._beat))
        self._beat = now
        self._starts = {n: t for n, t in self._starts.items() if now - t < DECODE}
        self.viewport().update()

    def showEvent(self, event):
        super().showEvent(event)
        self._beat, self._starts = time.monotonic(), {}
        self._decode([block.blockNumber() for block, _area in self._visible_blocks()])
        self.timer.start()

    def hideEvent(self, event):                      # 切到其他頁面或視窗最小化
        super().hideEvent(event)
        self.timer.stop()

    def viewportEvent(self, event):
        if event.type() == QEvent.Resize:
            self.rain.resize(event.size().width(), event.size().height())
        return super().viewportEvent(event)

    def paintEvent(self, event):
        view, ratio, now = self.viewport(), self.devicePixelRatioF(), time.monotonic()
        lines = [(block.blockNumber(), area, line) for block, area in self._visible_blocks() if block.text().strip()
                 for line in (block.layout().lineAt(i) for i in range(block.layout().lineCount()))]
        p = QPainter(view)
        p.fillRect(view.rect(), QColor(BACK))
        p.setOpacity(0.45 if lines else 0.9)         # 有記錄時瀑布調暗，文字後方再加深色底，確保看得清楚
        self.rain.paint(p, ratio)
        p.setOpacity(0.8)
        for _number, area, line in lines:
            p.fillRect(line.naturalTextRect().translated(area.topLeft()).adjusted(-4, 0, 6, 0), QColor(BACK))
        p.end()
        super().paintEvent(event)
        if self._starts:
            self._paint_decoding(lines, ratio, now)

    def _paint_decoding(self, lines, ratio, now):
        """尚未解碼的部分以跳動的代碼蓋住。"""
        p = QPainter(self.viewport())
        for number, area, line in lines:
            start = self._starts.get(number)
            if start is None or now - start >= DECODE:
                continue
            done = max(0.0, (now - start) / DECODE)
            box = line.naturalTextRect().translated(area.topLeft())
            left = box.left() + box.width() * done
            p.fillRect(QRectF(left, box.top(), box.right() - left + 1, box.height()), QColor(BACK))
            for i in range(int((box.right() - left) // CELL) + 1):
                self.rain.glyph(p, left + i * CELL, box.top() + (box.height() - CELL) / 2, random.randrange(len(GLYPHS)),
                                min(i, 3), ratio)
        p.end()
