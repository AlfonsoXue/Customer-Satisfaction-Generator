# -*- coding: utf-8 -*-
"""設定面板：顯示在主視窗內並蓋住後方畫面，不另開視窗(獨立的強制回應視窗曾使主視窗最小化後無法還原)。"""
import datetime
import os
from dataclasses import dataclass, replace

from PySide6.QtCore import QEvent, Qt
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import (QApplication, QCheckBox, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QLineEdit,
                               QVBoxLayout, QWidget)

from . import APP_DATE, APP_DEPT, APP_SUBTITLE, APP_TITLE, APP_VER, dialogs
from .runner import app_dir
from .widgets import ImageLabel, button, label, separator


@dataclass
class CleanOptions:
    """資料清理設定；欄位即傳給 runner.run_build 的 clean_opts。"""
    keep: str = "14 16 17 18 26"
    header: str = "3"
    qcol: str = "題號"
    subitems: bool = False
    password: str = ""                             # 檔案開啟密碼(常為人事代號)；不存檔
    save: bool = True                              # 清理後另存一份；檔名為「全球顧客滿意度 (MMMYYYY)_cleaned.xlsx」
    savedir: str = (r"\\omdfile\omd\PMS\17.WS服務檢討會-顧客滿意度與OCSS"
                    r"\01 全球滿意度彙整\01 顧客滿意度統計\滿意度資料庫\RAW DATA")


class Panel(QWidget):
    """面板基底：半透明遮罩＋置中的內容。開啟期間後方不能操作；Esc 視同取消。"""

    def __init__(self, window, title):
        super().__init__(window)
        self._content, self._back_to = window.content, window.focusWidget()
        frame = QFrame(self)
        frame.setObjectName("panel")
        outer = QGridLayout(self)
        outer.addWidget(frame, 0, 0, Qt.AlignCenter)
        box = QVBoxLayout(frame)
        box.setContentsMargins(14, 14, 14, 14)
        box.setSpacing(10)
        head = label(title, "heading")
        head.setContentsMargins(8, 0, 0, 0)
        box.addWidget(head)
        body = QFrame()
        body.setObjectName("panelBody")
        box.addWidget(body)
        self.grid = QGridLayout(body)
        self.grid.setContentsMargins(20, 14, 20, 16)
        self.grid.setHorizontalSpacing(20)
        self.grid.setVerticalSpacing(4)
        self.buttons = QHBoxLayout()
        self.buttons.setSpacing(8)
        box.addLayout(self.buttons)
        window.installEventFilter(self)

    def open(self, focus):
        self._content.setEnabled(False)
        self.setGeometry(self.parentWidget().rect())
        self.show()
        self.raise_()
        focus.setFocus()
        if isinstance(focus, QLineEdit):
            focus.selectAll()

    def close_panel(self):
        self.parentWidget().removeEventFilter(self)
        self._content.setEnabled(True)
        self.hide()
        if self._back_to is not None:                 # 回到開啟面板前的位置，方便鍵盤操作
            self._back_to.setFocus()
        self.deleteLater()

    def eventFilter(self, _watched, event):
        if event.type() == QEvent.Resize:
            self.setGeometry(self.parentWidget().rect())
        return False

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.close_panel()
        elif event.key() in (Qt.Key_Return, Qt.Key_Enter) and isinstance(self.window().focusWidget(), QLineEdit):
            self.accept()
        else:
            super().keyPressEvent(event)

    def paintEvent(self, _event):
        QPainter(self).fillRect(self.rect(), QColor(58, 70, 80, 90))

    def accept(self):
        self.close_panel()

    def ok_cancel(self, reset):
        self.reset_btn = button("還原預設", reset, width=92)
        self.ok_btn = button("確定", self.accept, "primary", 80)
        self.cancel_btn = button("取消", self.close_panel, width=80)
        self.buttons.addWidget(self.reset_btn)
        self.buttons.addStretch(1)
        self.buttons.addWidget(self.ok_btn)
        self.buttons.addWidget(self.cancel_btn)

    def reject_value(self, field, message):
        dialogs.warn(self.window(), "設定錯誤", message)
        field.setFocus()
        field.selectAll()


class AboutPanel(Panel):
    def __init__(self, window):
        super().__init__(window, "關於本程式")
        rows = [ImageLabel("logo.png", 36, window), label(APP_TITLE, "bold"), label(APP_SUBTITLE, "muted"),
                label(f"版本 {APP_VER}　最後更新 {APP_DATE}\n長榮航空 {APP_DEPT}", "muted"), separator(),
                label("僅獻給在PMS奮鬥的每一位\n希望這個小工具能夠節省到大家的時間"),
                label("此程式已開源，後續系統維護及更新請洽E09330"),
                label("介面使用 Qt for Python（PySide6，LGPLv3 授權）", "muted")]
        self.grid.setVerticalSpacing(9)
        for i, w in enumerate(rows):
            self.grid.addWidget(w, i, 0)
        self.buttons.addStretch(1)
        self.close_btn = button("關閉", self.close_panel, "primary", 80)
        self.buttons.addWidget(self.close_btn)
        self.open(self.close_btn)


class TargetPanel(Panel):
    """目標值設定。targets：目前自訂值 {年度: [各項目]} 或 None；確定後以 on_save 傳回同樣格式。"""

    def __init__(self, window, targets, on_save):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            import build_dashboard as engine       # 項目與預設值一律以引擎為準；第一次載入需一點時間
        finally:
            QApplication.restoreOverrideCursor()
        super().__init__(window, "目標值設定")
        self._engine, self._on_save = engine, on_save
        self.items = [name for name, _faces in engine.YEAR_ITEMS]

        def field():
            e = QLineEdit()
            e.setFixedWidth(90)
            e.setAlignment(Qt.AlignCenter)
            return e
        self.year, self.values = field(), [field() for _ in self.items]
        self.grid.addWidget(label("設定各項目的滿意度目標值", "bold"), 0, 0, 1, 2)
        for i, (text, e) in enumerate(zip(["適用年度", *self.items], [self.year, *self.values]), 1):
            self.grid.addWidget(label(text), i, 0)
            self.grid.addWidget(e, i, 1)
        self.grid.addWidget(label("只調整所選年度，過去年度的目標值不變。\n留空表示不設目標。", "muted"), i + 1, 0, 1, 2)
        self._filled = []                          # 最近一次由程式帶入的內容；用來判斷使用者是否改過
        if targets:
            (year, values), = targets.items()
            self.year.setText(year)
            self._fill(values)
            self._filled = None                    # 自訂值視為手動修改，改年度時不覆蓋
        else:
            self._reset()
        self.year.textChanged.connect(self._year_changed)
        self.ok_cancel(self._reset)
        self.open(self.values[0])

    def _fill(self, values):
        self._filled = ["" if v is None else f"{v:.2f}" if round(v, 2) == v else str(v) for v in values]
        for e, text in zip(self.values, self._filled):
            e.setText(text)

    def _year_changed(self, text):
        """改年度時帶入該年度的預設值；已手動修改過目標值則保留不動。"""
        if [e.text() for e in self.values] != self._filled:
            return
        try:
            self._fill(self._engine.targets_for(self._engine.parse_year(text)))
        except ValueError:                         # 年份尚未輸入完整
            pass

    def _reset(self):
        year = str(datetime.date.today().year)
        self.year.setText(year)
        self._fill(self._engine.targets_for(year))

    def accept(self):
        try:
            year = self._engine.parse_year(self.year.text())
        except ValueError:
            return self.reject_value(self.year, "「適用年度」須為 2000～2099 的 4 位數字。")
        values = []
        for name, e in zip(self.items, self.values):
            try:
                values.append(self._engine.parse_target(e.text()))
            except ValueError:
                return self.reject_value(e, f"「{name}」的目標值須為 1～5 的數字，或留空。")
        self._on_save(None if values == self._engine.targets_for(year) else {year: values})
        self.close_panel()


class CleanPanel(Panel):
    """資料清理設定；確定後以 on_save 傳回新的 CleanOptions，取消則不變。"""

    def __init__(self, window, options, on_save):
        super().__init__(window, "資料清理設定")
        self._on_save = on_save

        def field(width, center=False):
            e = QLineEdit()
            e.setFixedWidth(width)
            if center:
                e.setAlignment(Qt.AlignCenter)
            return e
        self.keep, self.header, self.qcol = field(380), field(80, True), field(180)
        self.password, self.savedir = field(180), field(300)
        self.password.setEchoMode(QLineEdit.Password)
        self.subitems = QCheckBox("一併保留子題（例：16.1 視為 16）")
        self.save = QCheckBox("清理後另存一份乾淨檔")
        self.reveal = QCheckBox("顯示")
        self.reveal.toggled.connect(lambda on: self.password.setEchoMode(QLineEdit.Normal if on else QLineEdit.Password))
        self.browse_btn = button("瀏覽…", self._browse, width=72)
        rows = [("保留題號", (self.keep,), "多個題號以空白或逗號分隔"),
                ("", (self.subitems,), None),
                ("標題所在列", (self.header,), "僅「一律清理」使用；「自動偵測」會自動尋找標題列"),
                ("題號欄位名稱", (self.qcol,), "找不到此欄的工作表會保留全部資料列"),
                ("檔案密碼", (self.password, self.reveal), "通常為人事代號；檔案沒有密碼時留空"),
                ("", (self.save,), None),
                ("另存資料夾", (self.savedir, self.browse_btn), "檔名為「全球顧客滿意度 (MMMYYYY)_cleaned.xlsx」，同名檔會被覆蓋")]
        r = 0
        for title, widgets, hint in rows:
            line = QHBoxLayout()
            line.setSpacing(8)
            line.setContentsMargins(0, 5, 0, 0)
            for w in widgets:
                line.addWidget(w)
            line.addStretch(1)
            if title:
                self.grid.addWidget(label(title), r, 0)
            self.grid.addLayout(line, r, 1)
            if hint:
                self.grid.addWidget(label(hint, "muted"), r + 1, 1)
            r += 2
        self._fill(options)
        self.ok_cancel(lambda: self._fill(CleanOptions()))
        self.open(self.keep)

    def _fill(self, o):
        for name in ("keep", "header", "qcol", "password", "savedir"):
            getattr(self, name).setText(getattr(o, name))
        self.subitems.setChecked(o.subitems)
        self.save.setChecked(o.save)

    def _browse(self):
        d = QFileDialog.getExistingDirectory(self.window(), "選擇清理檔另存資料夾", self.savedir.text() or app_dir())
        if d:
            self.savedir.setText(os.path.normpath(d))

    def accept(self):
        o = CleanOptions(self.keep.text().strip(), self.header.text().strip(), self.qcol.text().strip(),
                         self.subitems.isChecked(), self.password.text(), self.save.isChecked(), self.savedir.text().strip())
        if not o.keep:
            return self.reject_value(self.keep, "請至少輸入一個要保留的題號。")
        if not (o.header.isdecimal() and int(o.header) >= 1):
            return self.reject_value(self.header, "「標題所在列」必須是大於 0 的整數。")
        self._on_save(replace(o, qcol=o.qcol or CleanOptions.qcol))
        self.close_panel()
