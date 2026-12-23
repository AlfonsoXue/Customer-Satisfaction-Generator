# -*- coding: utf-8 -*-
"""主視窗。產生報表的工作在獨立程序執行；等待它的執行緒只透過訊號更新畫面。"""
import math
import os
import re
import sys
import threading
import time
import traceback
from dataclasses import asdict

from PySide6.QtCore import QEventLoop, QLibraryInfo, QSize, Qt, QTimer, QTranslator, Signal
from PySide6.QtGui import QIcon, QTextCursor
from PySide6.QtWidgets import (QApplication, QFileDialog, QHBoxLayout, QScrollArea, QVBoxLayout,
                               QWidget)

from . import APP_DATE, APP_DEPT, APP_SUBTITLE, APP_TITLE, APP_VER, OUTPUT_FILE, dialogs, runner
from .matrix import MatrixLog
from .panels import AboutPanel, CleanOptions, CleanPanel, TargetPanel
from .widgets import (ACCENT, ACCENT_HOVER, CAPTION, INK, START, START_HOVER, STYLE, WARN, WARN_HOVER, Backdrop, DoneBadge,
                      ElidedLabel, Glass, ImageLabel, Pages, ProgressBar, Segments, SettingRow, Step, TileGrid, asset, badge_icon,
                      button, icon, label, separator)

FILES, SETTINGS, LOG = range(3)                    # 右側頁面
READING = re.compile(r"讀取資料檔（(\d+)/")          # 引擎回報的階段名稱，用來得知正在讀第幾個檔案


class RunButton(QWidget):
    """執行區的按鈕，同一位置依狀態切換。剛切換時短暫不接受按下，避免連按兩下誤觸換上來的按鈕。"""

    def __init__(self, win):
        super().__init__()
        self.setObjectName("clear")
        self.setFixedHeight(52)
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(12)
        self.looks = {"idle": ("開始產生", START, START_HOVER, win.start),
                      "done": ("完成", ACCENT, ACCENT_HOVER, win.reset_progress),
                      "failed": ("重新產生", WARN, WARN_HOVER, win.start)}
        self.phase, self.changed, self.guard = "idle", 0.0, QApplication.doubleClickInterval() / 1000
        self.run = button("", self._guarded(lambda: self.looks[self.phase][3]()))
        self.pause = button("暫停", self._guarded(win.toggle_pause))
        self.stop = button("停止", self._guarded(win.stop))
        self.stop.setIcon(icon("stop", "#FFFFFF"))
        for b in (self.run, self.pause, self.stop):
            b.setIconSize(QSize(18, 18))
            row.addWidget(b, 1)
        self.run.setIconSize(QSize(28, 28))
        self.paint(self.stop, WARN, WARN_HOVER)
        self.set_phase("idle")

    def _guarded(self, slot):
        return lambda: slot() if time.monotonic() - self.changed > self.guard else None

    @staticmethod
    def paint(b, color, hover, text="white", border=None):
        border = border or color
        b.setStyleSheet(f"QPushButton {{ background: {color}; border: 2px solid {border}; color: {text}; font-size: 17px;"
                        f" font-weight: bold; border-radius: 26px; min-height: 48px; padding: 0; }}"
                        f"QPushButton:hover {{ background: {hover}; }} QPushButton[keys=\"true\"]:focus {{ border-color: {INK}; }}"
                        f"QPushButton:disabled {{ background: #A9B5AF; border-color: #A9B5AF; color: white; }}")

    def set_phase(self, phase):
        """idle=開始產生、running=暫停＋停止、done=完成(附徽章)、failed=重新產生。"""
        self.phase, self.changed = phase, time.monotonic()
        running = phase == "running"
        if running:
            self.set_paused(False)
            self.pause.setEnabled(True)
            self.stop.setEnabled(True)
        else:
            text, color, hover, _slot = self.looks[phase]
            self.run.setText(f" {text}" if phase == "done" else text)          # 徽章與文字之間留空
            self.run.setIcon(badge_icon(28, "#FFFFFF", ACCENT, 0) if phase == "done" else QIcon())
            self.paint(self.run, color, hover)
        self.run.setVisible(not running)
        self.pause.setVisible(running)
        self.stop.setVisible(running)

    def show_badge(self, t):
        if self.phase == "done":
            self.run.setIcon(badge_icon(28, "#FFFFFF", ACCENT, t))

    def set_paused(self, paused):
        self.pause.setText("繼續" if paused else "暫停")
        self.pause.setIcon(QIcon() if paused else icon("pause", INK))
        self.paint(self.pause, *((ACCENT, ACCENT_HOVER) if paused else ("#FFFFFF", "#EDF4F0", INK, "#BFCDC6")))


class MainWindow(Backdrop):
    logged = Signal(str)                           # 以下訊號由等待引擎的執行緒發出，Qt 會排入畫面執行緒處理
    progressed = Signal(float, str)
    ended = Signal(str, object)

    def __init__(self):
        super().__init__()
        self.files, self.targets, self.clean = [], None, CleanOptions()
        self.output = OUTPUT_FILE
        self.running, self.finished, self.control, self.closing = False, None, None, False
        self.current, self.target, self.stage, self.color = 0.0, 0.0, "", ACCENT
        self.started, self.held, self.eta = 0.0, None, None        # held：按下暫停的時間；None=未暫停
        self.before_log = FILES
        self.replacing = None                        # 選取匯出檔時已同意覆蓋的路徑，開始時不重複詢問
        self.beat = 0.0                              # 上次更新畫面的時間
        self.setWindowTitle(APP_TITLE)
        self.setMinimumSize(900, 580)
        self._build()
        self._sync()
        self.add_btn.setFocus()                      # 開啟後按 Enter 即可新增檔案
        self.logged.connect(self._append_log)
        self.progressed.connect(self._on_progress)
        self.ended.connect(self._finish)
        self.timer = QTimer(self, interval=16, timerType=Qt.PreciseTimer, timeout=self._tick)     # 約每秒 60 格

    # ---------------- 版面 ----------------
    def _build(self):
        whole = QVBoxLayout(self)
        whole.setContentsMargins(0, 0, 0, 0)
        self.content = QWidget()                   # 設定面板開啟時整塊停用
        self.content.setObjectName("clear")
        whole.addWidget(self.content)
        page = QVBoxLayout(self.content)
        page.setContentsMargins(28, 14, 28, 22)
        page.setSpacing(12)

        head, titles = QHBoxLayout(), QVBoxLayout()
        titles.setSpacing(0)
        titles.addWidget(label(APP_TITLE, "title"))
        titles.addWidget(label(APP_SUBTITLE, "onphoto"))
        head.setSpacing(12)
        head.addWidget(ImageLabel("icon.png", 36, self))
        head.addLayout(titles, 1)
        page.addLayout(head)

        body = QHBoxLayout()
        body.setSpacing(22)
        page.addLayout(body, 1)
        side, main = Glass("#0A3D30", .58), Glass("#FFFFFF", .84)
        self.glass = [side, main]
        side.setFixedWidth(256)
        body.addWidget(side)
        body.addWidget(main, 1)

        # ---- 左側：步驟、處理記錄、關於 ----
        left = QVBoxLayout(side)
        left.setContentsMargins(12, 14, 12, 12)
        left.setSpacing(0)
        self.steps = [Step(1, "選擇資料檔", lambda: self.show_page(FILES)),
                      Step(2, "確認設定", lambda: self.show_page(SETTINGS)),
                      Step(3, "產生報表", lambda: self.show_page(FILES), last=True)]
        for step in self.steps:
            left.addWidget(step)
        left.addStretch(1)
        self.log_btn = button("處理記錄", lambda: self.show_log(self.pages.currentIndex() != LOG), "nav", icon_name="log")
        self.log_btn.setCheckable(True)
        self.about_link = button("關於本程式", lambda: AboutPanel(self), "nav", icon_name="info")
        left.addWidget(self.log_btn)
        left.addWidget(self.about_link)
        version = label(f"版本 {APP_VER}　最後更新 {APP_DATE}\n{APP_DEPT}", "onphoto")
        version.setContentsMargins(12, 8, 0, 0)
        left.addWidget(version)

        # ---- 右側：頁面 ----
        right = QVBoxLayout(main)
        right.setContentsMargins(30, 20, 30, 22)
        right.setSpacing(12)
        top, texts = QHBoxLayout(), QVBoxLayout()
        texts.setSpacing(0)
        self.heading, self.subheading = label("", "page"), ElidedLabel(role="muted", mode=Qt.ElideMiddle)
        texts.addWidget(self.heading)
        texts.addWidget(self.subheading)
        self.clear_btn = button("清空", self.clear_files, width=68)
        self.add_btn = button("新增檔案", self.add_files, width=116, icon_name="plus")
        top.setSpacing(8)
        top.addLayout(texts, 1)
        top.addWidget(self.clear_btn)
        top.addWidget(self.add_btn)
        right.addLayout(top)
        self.grid, self.log = TileGrid(), MatrixLog()
        self.pages = Pages()
        self.scroll = self._scrolling(self.grid)
        self.settings_scroll = self._scrolling(self._settings_page())
        for w in (self.scroll, self.settings_scroll, self.log):
            self.pages.addWidget(w)
        right.addWidget(self.pages, 1)

        # ---- 右側：執行區(固定在下方) ----
        right.addWidget(separator())
        line, last = QHBoxLayout(), QHBoxLayout()
        self.status, self.percent, self.bar, self.note = label("", "status"), label("", "percent"), ProgressBar(), label("", "muted")
        self.badge = DoneBadge(28, lambda t: self.run_button.show_badge(t))      # 與按鈕上的徽章同步出現
        line.setSpacing(8)
        line.addWidget(self.badge)
        line.addWidget(self.status, 1)
        line.addWidget(self.percent)
        self.open_link = button("開啟所在資料夾", self.open_result, "link", icon_name="folder")
        last.addWidget(self.note, 1)
        last.addWidget(self.open_link)
        self.run_button = RunButton(self)
        run = QVBoxLayout()
        run.setSpacing(6)
        run.addLayout(line)
        run.addWidget(self.bar)
        run.addLayout(last)
        run.addSpacing(4)
        run.addWidget(self.run_button)
        right.addLayout(run)
        keep = self.open_link.sizePolicy()           # 隱藏時仍保留高度，版面不跳動
        keep.setRetainSizeWhenHidden(True)
        self.open_link.setSizePolicy(keep)
        self.settings = (self.add_btn, self.clear_btn, self.out_btn, self.mode, self.target_btn, self.clean_mode, self.clean_btn)
        self._show_idle()

    @staticmethod
    def _scrolling(widget):
        area = QScrollArea(widgetResizable=True)
        area.setFocusPolicy(Qt.NoFocus)              # 按 Tab 時不停在看不見的捲動區
        area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        area.viewport().setAutoFillBackground(False)
        widget.setAutoFillBackground(False)
        area.setWidget(widget)
        return area

    def _settings_page(self):
        self.out_btn = button("變更…", self.choose_output, width=76)
        self.mode = Segments({"重建所有頁籤": "FULL", "僅更新資料與標題": "DATA_ONLY"}, 312, self._sync)
        self.target_btn = button("設定…", lambda: TargetPanel(self, self.targets, self._set_targets), width=76)
        self.clean_mode = Segments({"自動偵測": "auto", "一律清理": "force", "不清理": "off"}, 270, self._sync)
        self.clean_btn = button("設定…", lambda: CleanPanel(self, self.clean, self._set_clean), width=76)
        self.cards = {"out": SettingRow("out", "匯出檔", [self.out_btn], Qt.ElideMiddle),
                      "mode": SettingRow("mode", "產生模式", [self.mode]),
                      "target": SettingRow("target", "目標值", [self.target_btn]),
                      "clean": SettingRow("clean", "資料清理", [self.clean_mode, self.clean_btn])}
        inside = QWidget()
        inside.setObjectName("clear")
        rows = QVBoxLayout(inside)
        rows.setContentsMargins(0, 0, 4, 0)
        rows.setSpacing(10)
        for card in self.cards.values():
            rows.addWidget(card)
        rows.addStretch(1)
        return inside

    def show_page(self, index):
        self.pages.go(index)
        self._sync()

    def show_log(self, show):
        if show and self.pages.currentIndex() != LOG:
            self.before_log = self.pages.currentIndex()
        self.show_page(LOG if show else self.before_log)       # 關閉時回到原本的頁面
        if show:
            self.log.moveCursor(QTextCursor.End)

    # ---------------- 設定 ----------------
    def _sync(self):
        """依目前設定與頁面更新標題、各列說明與步驟。"""
        page = self.pages.currentIndex()
        chosen = (f"已選 {len(self.files)} 個檔案，合計 {runner.format_size(sum(f['size'] for f in self.files))}" if self.files
                  else "尚未選擇檔案")
        busy = self.run_button.phase != "idle"
        self.heading.setText({FILES: "產生報表" if busy else "選擇資料檔", SETTINGS: "確認設定", LOG: "處理記錄"}[page])
        self.subheading.setText({FILES: chosen, SETTINGS: "通常不用調整，直接按「開始產生」即可", LOG: "產生過程的詳細訊息；⚠ 為需要留意的項目"}[page])
        self.add_btn.setVisible(page == FILES)
        self.clear_btn.setVisible(page == FILES)
        self.log_btn.setChecked(page == LOG)
        self.cards["out"].description.setText(self.output)
        self.cards["mode"].description.setText(
            "會覆蓋手動修改；請選入所有月份的檔案" if self.mode.value() == "FULL"
            else "只加入新的問卷，並更新標題與選單；保留分析頁的手動修改")
        self.cards["target"].description.setText(
            f"已自訂 {next(iter(self.targets))} 年目標值" if self.targets else "使用預設目標值")
        mode, o = self.clean_mode.value(), self.clean
        text = {"auto": "有浮水印或標題不在第 1 列時才清理", "force": f"保留題號 {o.keep}，標題第 {o.header} 列",
                "off": "直接讀取，不清理"}[mode]
        if mode != "off" and o.save:
            text += "；清理後另存一份"
        if o.password.strip():
            text += "；已設檔案密碼"
        self.cards["clean"].description.setText(text)
        self._show_steps(chosen)

    def _show_steps(self, chosen=None):
        """左側步驟：目前所在的步驟、已完成的步驟與簡短說明。"""
        phase, page = self.run_button.phase, self.pages.currentIndex()
        started = phase != "idle"
        states = ["done" if started or (self.files and page != FILES) else "now",
                  "done" if started else "now" if page == SETTINGS else "todo",
                  {"idle": "todo", "done": "done"}.get(phase, "now")]
        if page == LOG and not started:
            states = ["done" if self.files else "todo", "todo", "todo"]
        texts = [chosen or self.steps[0].text_, "重建所有頁籤" if self.mode.value() == "FULL" else "僅更新資料與標題",
                 {"idle": "就緒", "done": "匯出完成", "failed": self.status.text()}.get(phase, self.stage or "準備中")]
        for step, state, text in zip(self.steps, states, texts):
            step.show_state(state, text, step is self.steps[2] and phase == "running" and self.held is None)

    def _show_tiles(self, failed=False):
        """依引擎回報的階段標示各檔案：已讀取、讀取中、未讀取；失敗時標示讀到一半的檔案。"""
        found = READING.search(self.stage)
        at = int(found[1]) - 1 if found else len(self.files) if self.stage and self.stage != "準備中" else 0
        for i, tile in enumerate(self.grid.tiles):
            if self.run_button.phase == "idle":
                state = "idle"
            else:
                state = "done" if i < at else "idle" if i > at or not found else "active" if self.running else \
                    "failed" if failed else "idle"
            tile.set_state(state)
            if state == "active" and self.held is None:
                tile.update()

    def _set_targets(self, targets):
        self.targets = targets
        self._sync()

    def _set_clean(self, options):
        self.clean = options
        self._sync()

    def set_files(self, paths):
        """更新檔案清單；略過重複與已不存在的檔案。"""
        files = []
        for p in dict.fromkeys(os.path.abspath(p) for p in paths):
            try:
                files.append(runner.file_info(p))
            except OSError:
                continue
        for info in files:
            info["size_text"] = runner.format_size(info["size"])
        self.files = files
        self.grid.show_files(files, self.remove_file)
        order = [self.clear_btn, self.add_btn, *(t.remove_btn for t in self.grid.tiles), self.out_btn,
                 *self.mode.buttons.values(), self.target_btn, *self.clean_mode.buttons.values(), self.clean_btn, self.log,
                 self.open_link, self.run_button.run, self.run_button.pause, self.run_button.stop]
        for a, b in zip(order, order[1:]):
            QWidget.setTabOrder(a, b)
        self._sync()
        if self.run_button.phase == "done" or (self.run_button.phase == "failed" and not files):    # 上一次的結果不再適用
            self.reset_progress()

    def refresh_files(self):
        """重新讀取清單中的檔案(大小可能已改變)；回傳已不存在而移除的檔名。"""
        gone = [f["name"] for f in self.files if not os.path.exists(f["path"])]
        self.set_files([f["path"] for f in self.files])
        return gone

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "選擇要匯入的原始資料檔(可多選)", "",
                                                "Excel 活頁簿 (*.xlsx *.xls);;所有檔案 (*)")
        if paths:
            self.set_files([f["path"] for f in self.files] + paths)

    def remove_file(self, path):
        self.set_files([f["path"] for f in self.files if f["path"] != path])

    def clear_files(self):
        if self.files and dialogs.ask(self, "清空", "確定清空已選取的檔案清單嗎？(不影響原始檔)"):
            self.set_files([])

    def choose_output(self):
        replacing = self.mode.value() == "FULL"      # 僅更新資料時本來就要選既有檔案，不詢問覆蓋
        path, _ = QFileDialog.getSaveFileName(
            self, "選擇匯出路徑與檔名", self.output, "Excel 活頁簿 (*.xlsx)",
            options=QFileDialog.Option(0) if replacing else QFileDialog.DontConfirmOverwrite)
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
            if replacing and os.path.exists(path) and not dialogs.ask(self, "檔案已存在", f"{path}\n已經存在，要取代它嗎？", False):
                return
        self.output = os.path.normpath(path)
        self.replacing = self.output if replacing and os.path.exists(self.output) else None
        self._sync()

    # ---------------- 執行 ----------------
    def start(self):
        mode = self.mode.value()
        if not self.files:
            dialogs.warn(self, "尚未選取檔案", "請先按「新增檔案」選取要匯入的 DataExport*.xlsx。")
            return
        gone = self.refresh_files()
        if gone:
            dialogs.warn(self, "找不到檔案", "下列檔案已被移動或刪除，已從清單移除，請確認後再產生：\n" + "\n".join(gone))
            return
        modified = self._output_time()
        if self.closing:
            return
        if mode == "FULL" and modified and self.replacing != self.output:
            when = time.strftime("%Y/%m/%d %H:%M", time.localtime(modified))
            if not dialogs.ask(self, "匯出檔已存在", f"{self.output}\n最後修改：{when}\n\n"
                                                 "重建會覆蓋整份檔案，包括其他人的手動修改。確定要覆蓋嗎？", False):
                return
        if mode == "DATA_ONLY" and not modified:
            if not dialogs.ask(self, "提示", "「僅更新資料與標題」需要已存在的匯出檔。\n"
                                            "目前該檔不存在，將自動改為建立全部頁籤。是否繼續？"):
                return
        elif mode == "DATA_ONLY" and self.targets:
            if not dialogs.ask(self, "提示", "「僅更新資料與標題」會保留匯出檔內原有的目標值，您自訂的目標值不會套用。\n"
                                            "如需套用，請改選「重建所有頁籤」。\n\n仍要繼續嗎？"):
                return
        self.replacing = None
        self.badge.clear()
        self.log.clear()
        self.current, self.target, self.stage, self.color = 0.0, 0.0, "準備中", ACCENT
        self.started, self.held, self.eta, self.finished = time.monotonic(), None, None, None
        self.control = runner.RunControl()
        self._set_running(True)
        threading.Thread(target=self._work, daemon=True, args=(
            [f["path"] for f in self.files], self.output, mode, self.clean_mode.value(), asdict(self.clean), self.targets,
            self.control)).start()

    def _output_time(self):
        """匯出檔的最後修改時間(不存在為 None)。網路資料夾可能要等很久才回應，故在執行緒中查詢，畫面不會停住。"""
        found = []
        job = threading.Thread(target=lambda path: found.append(runner.modified_time(path)), args=(self.output,), daemon=True)
        job.start()
        job.join(0.15)
        if job.is_alive():
            before = [lab.text() for lab in (self.status, self.note, self.percent)]
            shade = self.status.property("shade")
            self._show_status("正在確認匯出位置…")
            self.content.setEnabled(False)
            loop, poll = QEventLoop(), QTimer(interval=50)
            poll.timeout.connect(lambda: None if job.is_alive() and not self.closing else loop.quit())
            poll.start()
            loop.exec()
            poll.stop()
            self.content.setEnabled(True)
            self._show_status(before[0], shade, *before[1:])
            self.run_button.run.setFocus()
        return found[0] if found else None

    def _work(self, files, output, mode, clean, options, targets, control):
        """在執行緒中等待引擎；只發訊號，不直接碰畫面。"""
        error = None

        def tell(signal, *args):
            if not self.closing:                     # 視窗關閉後訊號已失效
                signal.emit(*args)
        try:
            runner.run_build(files, output, mode, clean, options, lambda text: tell(self.logged, text), targets,
                             lambda ratio, stage: tell(self.progressed, ratio, stage), control)
        except runner.RunStopped as e:
            error = e
            tell(self.logged, "\n已停止產生，匯出檔沒有變更。\n")
        except Exception as e:  # noqa
            error = str(e) or e.__class__.__name__
            tell(self.logged, f"\n[錯誤] {error}\n")
        tell(self.ended, output, error)

    def _set_running(self, running):
        self.running = running
        for w in self.settings:
            w.setEnabled(not running)
        for tile in self.grid.tiles:
            tile.remove_btn.setVisible(not running)
        if running:
            self.run_button.set_phase("running")
            self.run_button.pause.setFocus()
            self.open_link.hide()
            self.beat = time.monotonic()
            self.show_page(FILES)
            self.timer.start()
            self._tick()
        else:
            self.timer.stop()

    def toggle_pause(self):
        if self.held is None:
            self.held = time.monotonic()
            self.control.pause()
        else:                                        # 暫停的時間不計入已用時間與剩餘時間
            self.started += time.monotonic() - self.held
            self.held = None
            self.control.resume()
        self.run_button.set_paused(self.held is not None)

    def stop(self):
        self.run_button.pause.setEnabled(False)
        self.run_button.stop.setEnabled(False)
        self.control.stop()

    def _on_progress(self, ratio, stage):
        self.target, self.stage = max(self.target, ratio), stage

    def _append_log(self, text):
        self.log.append_log(text)

    def _tick(self):
        """執行中持續更新進度、時間與動畫。依實際間隔計算，電腦忙碌時速度也一致。"""
        now, passed = time.monotonic(), time.monotonic() - self.beat
        self.beat = now
        self.current += (self.target - self.current) * (1 - math.exp(-3.2 * passed))
        elapsed = (self.held or time.monotonic()) - self.started
        note, percent, stopping = f"已用 {runner.format_duration(elapsed)}", int(self.current * 100), self.control.stop_at is not None
        if stopping:
            status = "正在停止…"
            note += "，正在寫入檔案，完成後結束" if self.control.writing else ""
        elif self.held is not None:
            status = "已暫停" if self.control.paused else "即將暫停…"
        else:
            status = f"{self.stage}…"
            if elapsed > 5 and self.target > 0.05:
                eta = elapsed * (1 - self.target) / self.target
                self.eta = eta if self.eta is None else self.eta + (eta - self.eta) * min(1, 0.6 * passed)
                note += "，即將完成" if self.eta < 4 else f"，約剩 {runner.format_duration(max(5, round(self.eta / 5) * 5))}"
            else:
                note += "，正在估算剩餘時間"
        moving = self.held is None
        self._show_status(status, INK, note, f"{percent}%")
        self.bar.show_state(self.current, ACCENT, moving)
        self._show_steps()
        self._show_tiles()

    def _show_status(self, text, color=INK, note="", percent=""):
        for lab, value in ((self.status, text), (self.note, note), (self.percent, percent)):
            if lab.text() != value:
                lab.setText(value)
        if self.status.property("shade") != color:
            self.status.setProperty("shade", color)
            self.status.setStyleSheet(f"color: {color};")
            self.percent.setStyleSheet(f"color: {WARN if color == WARN else ACCENT};")

    def _finish(self, output, error):
        stopped, ok = isinstance(error, runner.RunStopped), error is None and os.path.exists(output)
        spent = f"共用 {runner.format_duration((self.held or time.monotonic()) - self.started)}"
        self._set_running(False)
        self.refresh_files()
        if error is None and not ok:
            self._append_log(f"\n[錯誤] 程式執行結束，但找不到輸出檔：{output}\n")
        warned = "⚠" in self.log.toPlainText()
        self.color, self.current, self.held = ACCENT if ok else WARN, 1.0 if ok else self.current, None
        self._show_status("匯出完成，請查看處理記錄中的提醒（⚠）" if ok and warned else "匯出完成" if ok
                          else "已停止，匯出檔沒有變更" if stopped else "未完成，請查看處理記錄", self.color, spent,
                          "100%" if ok else f"{int(self.current * 100)}%")
        self.bar.show_state(self.current, self.color)
        self.finished = output if ok else None
        self.open_link.setVisible(ok)
        self.run_button.set_phase("done" if ok else "failed")
        if ok:
            self.badge.play()
        self._sync()
        self._show_tiles(failed=not stopped)
        if self.content.isEnabled():
            self.run_button.run.setFocus()
        if stopped:
            return
        if warned or not ok:
            self.show_log(True)
        QApplication.alert(self)                     # 使用者正在看其他視窗時，閃爍工作列圖示提醒

    def _show_idle(self):
        self.badge.clear()
        self._show_status("就緒", percent="0%")
        self.bar.show_state(0.0)
        self.open_link.hide()

    def reset_progress(self):
        """看過結果後，進度歸零、回到可開始的狀態。"""
        self.current, self.target, self.finished = 0.0, 0.0, None
        self.run_button.set_phase("idle")
        self._show_idle()
        self._show_tiles()
        self.show_page(FILES)

    def open_result(self):
        if not runner.open_folder(self.finished):
            dialogs.info(self, "檔案位置", f"無法自動開啟資料夾，請手動前往：\n{os.path.dirname(os.path.abspath(self.finished))}")

    def closeEvent(self, event):
        if self.running and not dialogs.ask(
                self, "仍在產生中", "報表還沒產生完成，現在關閉會停止產生；若正在寫入檔案，檔案可能毀損。\n"
                                  "建議先按「停止」再關閉。\n\n確定要直接關閉嗎？", False):
            event.ignore()
        else:
            self.closing = True
            self.timer.stop()

    def place(self, area):
        """放在螢幕可用範圍 area 的中央；螢幕小或縮放比例高時縮小高度，標題列一定看得到。"""
        title = 32                                   # 標題列高度(約略)
        room = area.height() - title
        self.setMinimumSize(min(900, area.width()), min(580, room))
        self.resize(min(1120, area.width()), min(720, max(580, room - 28), room))
        self.move(area.left() + (area.width() - self.width()) // 2, area.top() + (room - self.height()) // 2)

    def report_exception(self, kind, value, trace):
        """程式錯誤顯示在處理記錄，方便回報；打包後沒有主控台，否則按鈕會看似沒有反應。同一錯誤只列一次。"""
        text = "".join(traceback.format_exception(kind, value, trace))
        if sys.stderr:
            sys.stderr.write(text)
        if text not in self.log.toPlainText():
            self._append_log(f"\n[程式錯誤] 請將以下內容提供給維護人員：\n{text}")
            self.show_log(True)


def tint_caption(handle):
    """Windows 11：標題列顏色與背景照片上緣一致；Windows 10 不支援，維持原色。"""
    try:
        import ctypes
        for attribute, color in ((35, CAPTION), (36, "#FFFFFF")):           # 底色、文字色
            r, g, b = (int(color[i:i + 2], 16) for i in (1, 3, 5))
            value = ctypes.c_int(r | g << 8 | b << 16)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(ctypes.c_void_p(handle), attribute, ctypes.byref(value), 4)
    except Exception:                                # 只影響外觀
        pass


def launch():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("EVAAir.SatisfactionDashboard.Builder")
        except Exception:                            # 只影響工作列圖示的歸類
            pass
    app = QApplication(sys.argv[:1])
    app.setStyle("Fusion")                           # 固定淺色樣式，不隨 Windows 深色模式改變
    app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    app.setStyleSheet(STYLE)
    app.setWindowIcon(QIcon(asset("icon.png")))
    translator = QTranslator(app)                    # Qt 內建文字(右鍵選單等)使用繁體中文
    if translator.load("qtbase_zh_TW", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
        app.installTranslator(translator)
    win = MainWindow()
    sys.excepthook = win.report_exception
    if app.primaryScreen():                          # 遠端桌面等情況可能暫時沒有螢幕資訊
        win.place(app.primaryScreen().availableGeometry())
    else:
        win.resize(1120, 720)
    win.show()
    if sys.platform == "win32":
        tint_caption(int(win.winId()))
    return app.exec()
