# -*- coding: utf-8 -*-
"""主視窗。產生報表的工作在獨立程序執行；等待它的執行緒只透過訊號更新畫面。"""
import os
import sys
import threading
import time
from dataclasses import asdict

from PySide6.QtCore import QLibraryInfo, QPoint, Qt, QTimer, QTranslator, Signal
from PySide6.QtGui import QIcon, QTextCursor
from PySide6.QtWidgets import (QApplication, QFileDialog, QHBoxLayout, QPlainTextEdit, QScrollArea, QVBoxLayout,
                               QWidget)

from . import APP_DATE, APP_DEPT, APP_SUBTITLE, APP_TITLE, APP_VER, dialogs, runner
from .panels import AboutPanel, CleanOptions, CleanPanel, TargetPanel
from .widgets import (ACCENT, ACCENT_HOVER, INK, PAUSE, PAUSE_HOVER, START, START_HOVER, STYLE, WARN, WARN_HOVER, Backdrop,
                      Card, ElidedLabel, ProgressBar, Segments, SettingCard, Spinner, asset, button, image_label, label,
                      separator)

RUN_W, MARGIN = 144, 28


class FileRow(QWidget):
    def __init__(self, info, on_remove, parent):
        super().__init__()
        self.setObjectName("clear")
        self.path = info["path"]
        self.setFixedHeight(40)
        row = QHBoxLayout(self)
        row.setContentsMargins(4, 0, 0, 0)
        row.setSpacing(12)
        row.addWidget(image_label("file.png", 20, parent))
        row.addWidget(ElidedLabel(info["name"], Qt.ElideMiddle), 1)
        row.addWidget(label(runner.format_size(info["size"]), "muted"))
        self.remove_btn = button("✕", lambda: on_remove(self.path), "remove", 24)
        self.remove_btn.setToolTip("移除此檔案")
        row.addWidget(self.remove_btn)


class RunButton(QWidget):
    """執行區右側的按鈕，同一位置依狀態切換。"""

    def __init__(self, win):
        super().__init__()
        self.setObjectName("clear")
        self.setFixedSize(RUN_W, 44)
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        self.looks = {"idle": ("開始產生", START, START_HOVER, win.start),
                      "done": ("✓ 完成", ACCENT, ACCENT_HOVER, win.reset_progress),
                      "failed": ("重新產生", WARN, WARN_HOVER, win.start)}
        self.phase = "idle"
        self.run = button("", lambda: self.looks[self.phase][3]())
        self.pause = button("暫停", win.toggle_pause)
        self.stop = button("停止", win.stop)
        for b in (self.run, self.pause, self.stop):
            row.addWidget(b)
        self.paint(self.stop, WARN, WARN_HOVER)
        self.set_phase("idle")

    @staticmethod
    def paint(b, color, hover):
        b.setStyleSheet(f"QPushButton {{ background: {color}; border: 2px solid {color}; color: white; font-size: 16px;"
                        f" font-weight: bold; border-radius: 6px; min-height: 40px; padding: 0; }}"
                        f"QPushButton:hover {{ background: {hover}; }} QPushButton:focus {{ border-color: {hover}; }}"
                        f"QPushButton:disabled {{ background: #A9B0B5; border-color: #A9B0B5; }}")

    def set_phase(self, phase):
        """idle=開始產生、running=暫停＋停止、done=✓ 完成、failed=重新產生。"""
        self.phase = phase
        running = phase == "running"
        if running:
            self.set_paused(False)
            self.pause.setEnabled(True)
            self.stop.setEnabled(True)
        else:
            text, color, hover, _slot = self.looks[phase]
            self.run.setText(text)
            self.paint(self.run, color, hover)
        self.run.setVisible(not running)
        self.pause.setVisible(running)
        self.stop.setVisible(running)

    def set_paused(self, paused):
        self.pause.setText("繼續" if paused else "暫停")
        self.paint(self.pause, *((ACCENT, ACCENT_HOVER) if paused else (PAUSE, PAUSE_HOVER)))


class MainWindow(Backdrop):
    logged = Signal(str)                           # 以下訊號由等待引擎的執行緒發出，Qt 會排入畫面執行緒處理
    progressed = Signal(float, str)
    ended = Signal(str, object)

    def __init__(self):
        super().__init__()
        self.files, self.targets, self.clean = [], None, CleanOptions()
        self.output = os.path.join(runner.app_dir(), "EVA_旅客滿意度互動分析.xlsx")
        self.running, self.finished, self.control = False, None, None
        self.current, self.target, self.stage, self.color = 0.0, 0.0, "", ACCENT
        self.started, self.held, self.eta = 0.0, None, None        # held：按下暫停的時間；None=未暫停
        self.setWindowTitle(APP_TITLE)
        self.setMinimumSize(760, 570)
        self._build()
        self._sync()
        self.logged.connect(self._append_log)
        self.progressed.connect(self._on_progress)
        self.ended.connect(self._finish)
        self.timer = QTimer(self, interval=50, timeout=self._tick)

    # ---------------- 版面 ----------------
    def _build(self):
        whole = QVBoxLayout(self)
        whole.setContentsMargins(0, 0, 0, 0)
        self.content = QWidget()                   # 設定面板開啟時整塊停用
        self.content.setObjectName("page")
        whole.addWidget(self.content)
        page = QVBoxLayout(self.content)
        page.setContentsMargins(MARGIN, 16, MARGIN - 10, 8)
        page.setSpacing(6)

        head, titles = QHBoxLayout(), QVBoxLayout()
        titles.setSpacing(0)
        titles.addWidget(label(APP_TITLE, "title"))
        titles.addWidget(label(APP_SUBTITLE, "muted"))
        head.addLayout(titles, 1)
        head.addWidget(image_label("logo.png", 36, self))
        head.setContentsMargins(0, 0, 10, 6)
        page.addLayout(head)

        # ---- 設定區(放不下時可捲動) ----
        self.scroll = QScrollArea(widgetResizable=True)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.viewport().setAutoFillBackground(False)
        inside = QWidget()
        inside.setObjectName("page")
        self.scroll.setWidget(inside)
        cards = QVBoxLayout(inside)
        cards.setContentsMargins(0, 0, 10, 0)
        cards.setSpacing(8)
        self.add_btn = button("＋ 新增檔案", self.add_files, width=112)
        self.clear_btn = button("清空", self.clear_files, width=64)
        self.out_btn = button("變更…", self.choose_output, width=72)
        self.mode = Segments({"重建所有頁籤": "FULL", "僅更新資料與標題": "DATA_ONLY"}, 310, self._sync)
        self.target_btn = button("設定…", lambda: TargetPanel(self, self.targets, self._set_targets), width=72)
        self.clean_mode = Segments({"自動偵測": "auto", "一律清理": "force", "不清理": "off"}, 282, self._sync)
        self.clean_btn = button("設定…", lambda: CleanPanel(self, self.clean, self._set_clean), width=72)
        self.files_card = Card()
        box = QVBoxLayout(self.files_card)
        box.setContentsMargins(16, 11, 16, 11)
        top, texts = QHBoxLayout(), QVBoxLayout()
        texts.setSpacing(1)
        texts.addWidget(label("資料檔", "bold"))
        self.files_label = ElidedLabel(role="muted")
        texts.addWidget(self.files_label)
        top.setSpacing(8)
        top.addLayout(texts, 1)
        top.addWidget(self.clear_btn)
        top.addWidget(self.add_btn)
        box.addLayout(top)
        self.file_box = QVBoxLayout()
        self.file_box.setSpacing(0)
        box.setSpacing(8)
        box.addLayout(self.file_box)
        self.cards = {"out": SettingCard("out.png", "匯出檔", [self.out_btn], self, Qt.ElideMiddle),
                      "mode": SettingCard("mode.png", "產生模式", [self.mode], self),
                      "target": SettingCard("target.png", "目標值", [self.target_btn], self),
                      "clean": SettingCard("clean.png", "資料清理", [self.clean_mode, self.clean_btn], self)}
        for card in (self.files_card, *self.cards.values()):
            cards.addWidget(card)
        cards.addStretch(1)
        page.addWidget(self.scroll, 1)

        # ---- 執行區 ----
        run_card = Card()
        outer = QVBoxLayout(run_card)
        outer.setContentsMargins(16, 10, 16, 10)
        outer.setSpacing(8)
        row, left, first, last = QHBoxLayout(), QVBoxLayout(), QHBoxLayout(), QHBoxLayout()
        self.spinner, self.status, self.bar, self.note = Spinner(), label("", "bold"), ProgressBar(), label("", "muted")
        self.log_link = button("", lambda: self.show_log(self.log.isHidden()), "link")
        self.open_link = button("開啟所在資料夾", self.open_result, "link")
        self.open_link.setProperty("accent", True)
        first.setSpacing(6)
        first.addWidget(self.spinner)
        first.addWidget(self.status, 1)
        last.setSpacing(16)
        last.addWidget(self.log_link)
        last.addWidget(self.open_link)
        last.addStretch(1)
        last.addWidget(self.note)
        left.setSpacing(4)
        left.addLayout(first)
        left.addWidget(self.bar)
        left.addLayout(last)
        self.run_button = RunButton(self)
        row.setSpacing(16)
        row.addLayout(left, 1)
        row.addWidget(self.run_button)
        outer.addLayout(row)
        self.log = QPlainTextEdit(readOnly=True)
        self.log.setFixedHeight(150)
        outer.addWidget(self.log)
        wrap = QHBoxLayout()
        wrap.setContentsMargins(0, 0, 10, 0)
        wrap.addWidget(run_card)
        page.addLayout(wrap)

        foot = QHBoxLayout()
        foot.setContentsMargins(0, 0, 10, 0)
        self.about_link = button("關於本程式", lambda: AboutPanel(self), "link")
        self.about_link.setProperty("accent", True)
        foot.addWidget(self.about_link)
        foot.addStretch(1)
        foot.addWidget(label(f"版本 {APP_VER}　{APP_DEPT}　最後更新 {APP_DATE}", "muted"))
        page.addLayout(foot)
        self.settings = (self.add_btn, self.clear_btn, self.out_btn, self.mode, self.target_btn, self.clean_mode, self.clean_btn)
        self.show_log(False)
        self._show_idle()

    # ---------------- 設定 ----------------
    def _sync(self):
        """依目前設定更新各列說明文字。"""
        self.files_label.setText(
            f"已選 {len(self.files)} 個檔案，合計 {runner.format_size(sum(f['size'] for f in self.files))}" if self.files
            else "請新增要匯入的 DataExport*.xlsx，可一次選取多個")
        self.cards["out"].description.setText(self.output)
        self.cards["mode"].description.setText(
            "內容最完整，請選入所有月份的檔案；會覆蓋分析頁的手動修改" if self.mode.value() == "FULL"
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
        self.files = files
        while self.file_box.count():
            old = self.file_box.takeAt(0).widget()
            old.hide()
            old.deleteLater()
        for info in files:
            self.file_box.addWidget(separator())
            self.file_box.addWidget(FileRow(info, self.remove_file, self))
        self._sync()
        if self.run_button.phase == "done":          # 換了檔案，上一次的結果不再適用
            self.reset_progress()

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
        self._sync()

    # ---------------- 執行 ----------------
    def start(self):
        mode = self.mode.value()
        if not self.files:
            dialogs.warn(self, "尚未選取檔案", "請先按「新增檔案」選取要匯入的 DataExport*.xlsx。")
            return
        if mode == "DATA_ONLY" and not os.path.exists(self.output):
            if not dialogs.ask(self, "提示", "「僅更新資料與標題」需要已存在的匯出檔。\n"
                                            "目前該檔不存在，將自動改為建立全部頁籤。是否繼續？"):
                return
        elif mode == "DATA_ONLY" and self.targets:
            if not dialogs.ask(self, "提示", "「僅更新資料與標題」會保留匯出檔內原有的目標值，您自訂的目標值不會套用。\n"
                                            "如需套用，請改選「重建所有頁籤」。\n\n仍要繼續嗎？"):
                return
        self.log.clear()
        self.current, self.target, self.stage, self.color = 0.0, 0.0, "準備中", ACCENT
        self.started, self.held, self.eta, self.finished = time.monotonic(), None, None, None
        self.control = runner.RunControl()
        self._set_running(True)
        threading.Thread(target=self._work, daemon=True, args=(
            [f["path"] for f in self.files], self.output, mode, self.clean_mode.value(), asdict(self.clean), self.targets,
            self.control)).start()

    def _work(self, files, output, mode, clean, options, targets, control):
        """在執行緒中等待引擎；只發訊號，不直接碰畫面。"""
        error = None
        try:
            runner.run_build(files, output, mode, clean, options, self.logged.emit, targets, self.progressed.emit, control)
        except runner.RunStopped as e:
            error = e
            self.logged.emit("\n已停止產生，匯出檔沒有變更。\n")
        except Exception as e:  # noqa
            error = str(e) or e.__class__.__name__
            self.logged.emit(f"\n[錯誤] {error}\n")
        self.ended.emit(output, error)

    def _set_running(self, running):
        self.running = running
        for w in self.settings:
            w.setEnabled(not running)
        for i in range(self.file_box.count()):
            row = self.file_box.itemAt(i).widget()
            if isinstance(row, FileRow):
                row.remove_btn.setEnabled(not running)
        if running:
            self.run_button.set_phase("running")
            self.open_link.hide()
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
        self.log.moveCursor(QTextCursor.End)
        self.log.insertPlainText(text)
        self.log.moveCursor(QTextCursor.End)

    def _tick(self):
        """執行中每 50 毫秒更新一次進度、時間與動畫。"""
        self.current += (self.target - self.current) * 0.15
        elapsed = (self.held or time.monotonic()) - self.started
        note, percent, stopping = f"已用 {runner.format_duration(elapsed)}", int(self.current * 100), self.control.stop_at is not None
        if stopping:
            status = "正在停止…"
            note += "，正在寫入檔案，完成後結束" if self.control.writing else ""
        elif self.held is not None:
            status = f"{'已暫停' if self.control.paused else '即將暫停'}（{percent}%）"
        else:
            status = f"{self.stage}… {percent}%"
            if elapsed > 5 and self.target > 0.05:
                eta = elapsed * (1 - self.target) / self.target
                self.eta = eta if self.eta is None else self.eta + (eta - self.eta) * 0.03
                note += "，即將完成" if self.eta < 4 else f"，約剩 {runner.format_duration(max(5, round(self.eta / 5) * 5))}"
            else:
                note += "，正在估算剩餘時間"
        moving = self.held is None
        self._show_status(status, INK, note, moving)
        self.bar.show_state(self.current, ACCENT, moving)

    def _show_status(self, text, color=INK, note="", moving=False):
        self.status.setText(text)
        self.status.setStyleSheet(f"color: {color};")
        self.note.setText(note)
        self.spinner.setVisible(moving)
        self.spinner.update()

    def _finish(self, output, error):
        stopped, ok = isinstance(error, runner.RunStopped), error is None and os.path.exists(output)
        spent = f"共用 {runner.format_duration((self.held or time.monotonic()) - self.started)}"
        self._set_running(False)
        if error is None and not ok:
            self._append_log(f"\n[錯誤] 程式執行結束，但找不到輸出檔：{output}\n")
        warned = "⚠" in self.log.toPlainText()
        self.color, self.current, self.held = ACCENT if ok else WARN, 1.0 if ok else self.current, None
        self._show_status("✓ 匯出完成，請查看處理記錄中的提醒（⚠）" if ok and warned else "✓ 匯出完成" if ok
                          else "已停止，匯出檔沒有變更" if stopped else "未完成，請查看處理記錄", self.color, spent)
        self.bar.show_state(self.current, self.color)
        self.finished = output if ok else None
        self.open_link.setVisible(ok)
        self.run_button.set_phase("done" if ok else "failed")
        if stopped:
            return
        if warned or not ok:
            self.show_log(True)
        QApplication.alert(self)                     # 使用者正在看其他視窗時，閃爍工作列圖示提醒

    def _show_idle(self):
        self._show_status("就緒")
        self.bar.show_state(0.0)
        self.open_link.hide()

    def reset_progress(self):
        """看過結果後，進度歸零、回到可開始的狀態。"""
        self.current, self.target, self.finished = 0.0, 0.0, None
        self.run_button.set_phase("idle")
        self._show_idle()

    def show_log(self, show):
        self.log.setVisible(show)
        self.log_link.setText("收合處理記錄 ▴" if show else "檢視處理記錄 ▾")
        if show:
            self.log.moveCursor(QTextCursor.End)

    def open_result(self):
        if not runner.open_folder(self.finished):
            dialogs.info(self, "檔案位置", f"無法自動開啟資料夾，請手動前往：\n{os.path.dirname(os.path.abspath(self.finished))}")

    def closeEvent(self, event):
        if self.running and not dialogs.ask(
                self, "仍在產生中", "報表還沒產生完成，現在關閉會停止產生；若正在寫入檔案，檔案可能毀損。\n"
                                  "建議先按「停止」再關閉。\n\n確定要直接關閉嗎？", False):
            event.ignore()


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
    win.resize(860, 760)
    if app.primaryScreen():                          # 遠端桌面等情況可能暫時沒有螢幕資訊
        screen = app.primaryScreen().availableGeometry()
        win.resize(860, min(760, max(570, screen.height() - 60)))
        win.move(screen.center() - QPoint(win.width() // 2, win.height() // 2))
    win.show()
    return app.exec()
