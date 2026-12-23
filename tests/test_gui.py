# -*- coding: utf-8 -*-
"""介面測試：在記憶體中的畫面(offscreen)操作真正的視窗，不需要螢幕。沒有安裝 PySide6 時略過。"""
import os
import sys
import time

import openpyxl
import pytest

import evakit as kit

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
pytest.importorskip("PySide6.QtWidgets", exc_type=ImportError)
from PySide6.QtCore import QEvent, QPoint, QPropertyAnimation, QRect, Qt, QTimer  # noqa: E402
from PySide6.QtGui import QColor, QKeyEvent  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication, QFileDialog, QLabel, QWidget  # noqa: E402

sys.path.insert(0, str(kit.ROOT))
from eva_gui import dialogs, matrix, panels, runner, widgets, window  # noqa: E402

pytestmark = pytest.mark.gui


def pump(seconds=0.05):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        QApplication.processEvents()
        time.sleep(0.005)


def until(condition, limit=60):
    end = time.monotonic() + limit
    while not condition():
        assert time.monotonic() < end, "等待逾時"
        pump(0.02)


class Driver:
    """操作視窗並記錄跳出的訊息框。answers：依序回答「是/否」，預設「是」。"""

    def __init__(self, win, monkeypatch, folder):
        self.win, self.patch, self.folder, self.boxes, self.answers = win, monkeypatch, folder, [], []
        monkeypatch.setattr(dialogs, "warn", lambda _p, title, text: self.boxes.append((title, text)))
        monkeypatch.setattr(dialogs, "info", lambda _p, title, text: self.boxes.append((title, text)))
        monkeypatch.setattr(dialogs, "ask", self._ask)
        win.output = str(folder / "報表.xlsx")
        win.clean.save = False                              # 絕不寫入公司網路資料夾
        win.run_button.guard = 0                            # 測試會立刻接著按下一個按鈕

    def _ask(self, _parent, title, text, default=True):
        self.boxes.append((title, text))
        return self.answers.pop(0) if self.answers else True

    def add(self, *paths):
        self.patch.setattr(QFileDialog, "getOpenFileNames", lambda *a, **k: ([str(p) for p in paths], ""))
        self.click(self.win.add_btn)

    @staticmethod
    def click(b):
        assert b.isVisible() and b.isEnabled(), b.text()
        QTest.mouseClick(b, Qt.LeftButton)
        pump()

    def panel(self):
        return next((p for p in self.win.findChildren(panels.Panel) if p.isVisible()), None)

    def buttons(self):
        """執行區目前看得到的按鈕文字。"""
        r = self.win.run_button
        return [b.text().strip() for b in (r.run, r.pause, r.stop) if b.isVisible()]

    def start(self):
        self.click(self.win.run_button.run)

    def finish(self, limit=120):
        until(lambda: not self.win.running, limit)
        pump()

    def rows(self):
        return [t for t in self.win.grid.tiles if t.isVisible()]

    def names(self):
        return [f["name"] for f in self.win.files]

    def texts(self, parent=None):
        return " ".join(w.text() for w in (parent or self.win).findChildren(QLabel) if w.isVisible())

    def states(self):
        return [t.state for t in self.win.grid.tiles]

    def page(self, number):
        """按左側步驟切換頁面。"""
        self.click(self.win.steps[number])


@pytest.fixture(scope="session")
def app():
    a = QApplication.instance() or QApplication([])
    a.setStyle("Fusion")
    a.setStyleSheet(widgets.STYLE)
    return a


@pytest.fixture
def ui(app, monkeypatch, tmp_path):
    widgets.Keys.used = False
    win = window.MainWindow()
    win.resize(1120, 720)
    win.show()
    pump()
    yield Driver(win, monkeypatch, tmp_path)
    if win.running:
        win.control.stop()
        until(lambda: not win.running)
    win.hide()
    win.deleteLater()
    pump()


@pytest.fixture
def fake(monkeypatch):
    """以替身取代產生程序。go=False 時停在 50%。"""
    class Fake:
        calls, go, error, warn, create = [], True, None, False, True
    job = Fake()
    job.calls = []

    def run_build(files, output, mode, clean, options, log_cb, targets, progress_cb, control):
        job.calls.append(dict(files=files, output=output, mode=mode, clean=clean, options=options, targets=targets))
        progress_cb(0.5, "建立分析頁籤")
        while not job.go:
            if control.stop_at:
                raise runner.RunStopped
            time.sleep(0.01)
        if job.warn:
            log_cb("　⚠ 測試提醒\n")
        if job.error:
            raise RuntimeError(job.error)
        if job.create:
            open(output, "w").write("x")
    monkeypatch.setattr(runner, "run_build", run_build)
    return job


@pytest.fixture
def files(tmp_path):
    out = [tmp_path / n for n in ("a.xlsx", "b.xlsx")]
    for f in out:
        f.write_text("x")
    return out


# ============================ 畫面 ============================
@pytest.mark.parametrize("size", [(900, 580), (1120, 720), (1700, 1000)])
def test_layout_fits_at_every_size(ui, files, size):
    """所有控制項都在視窗內、文字不被切掉；放不下時設定頁可捲動，執行區固定可見。"""
    ui.add(*files)
    ui.win.resize(*size)
    ui.page(1)
    pump(0.3)
    for w in (ui.win.run_button, ui.win.about_link, ui.win.bar, *ui.win.steps):
        at = w.mapTo(ui.win, w.rect().bottomRight())
        assert w.isVisible() and at.x() < size[0] and at.y() < size[1]
    for b in (ui.win.add_btn, ui.win.clear_btn, ui.win.out_btn, *ui.win.mode.buttons.values(), *ui.win.clean_mode.buttons.values()):
        assert b.fontMetrics().horizontalAdvance(b.text()) < b.width(), b.text()
    ui.win.settings_scroll.ensureWidgetVisible(ui.win.clean_btn)
    pump()
    assert not ui.win.clean_btn.visibleRegion().isEmpty()


def test_background_photo_and_footer(ui):
    """v3.2 背景照片看得見；v3.1 顯示版本、單位與日期。玻璃面板底色須與文字有足夠對比。"""
    image = ui.win.grab().toImage()
    assert len({image.pixel(5, y) for y in range(0, image.height(), 5)}) > 10
    side, main = ui.win.glass
    for panel, ok in ((side, lambda c: c.lightness() < 125), (main, lambda c: c.lightness() > 205)):
        box = panel.geometry().adjusted(6, 40, -6, -40)
        for x in (box.left(), box.right()):
            assert all(ok(QColor(image.pixel(panel.parentWidget().mapTo(ui.win, QPoint(x, y))))) for y in range(box.top(), box.bottom(), 7))
    text = ui.texts()
    assert "運航管理部客運運務課" in text and "版本 v" in text and "最後更新" in text


def test_images_exist(app):
    for name in ("background.jpg", "icon.png", "logo.png"):
        assert os.path.getsize(widgets.asset(name)) > 100
    source = "".join(f.read_text(encoding="utf-8") for f in (kit.ROOT / "eva_gui").glob("*.py"))
    icons = [f for f in os.listdir(widgets.ASSETS) if f.endswith(".svg")]
    for name in icons:                                      # 每個圖示都畫得出來，且沒有多餘的檔案
        image = widgets.icon(name[:-4], "#123456").pixmap(20, 20).toImage()
        assert any(QColor.fromRgba(image.pixel(x, y)).alpha() for x in range(20) for y in range(20)), name
        assert f'"{name[:-4]}"' in source, name


# ============================ 檔案與匯出路徑 ============================
def test_file_list(ui, files, tmp_path):
    a, b = files
    ui.add(a, b)
    ui.add(a)                                               # 重複加入 → 略過
    assert ui.names() == ["a.xlsx", "b.xlsx"] and "已選 2 個檔案" in ui.texts()
    ui.click(ui.rows()[0].remove_btn)
    assert ui.names() == ["b.xlsx"]
    b.unlink()                                              # 已不存在的檔案自動移除
    ui.add(a)
    assert ui.names() == ["a.xlsx"]
    ui.answers = [False]
    ui.click(ui.win.clear_btn)
    assert ui.names() == ["a.xlsx"]
    ui.click(ui.win.clear_btn)
    assert ui.names() == [] and len(ui.boxes) == 2


def test_output_path(ui, tmp_path):
    """v3.0：僅更新模式選取既有匯出檔時不詢問覆蓋；沒有輸入副檔名時自動補上，且不會默默覆蓋。"""
    asked = []

    def save_as(*a, options, **k):
        asked.append(options == QFileDialog.DontConfirmOverwrite)
        return str(tmp_path / "新檔"), ""
    ui.patch.setattr(QFileDialog, "getSaveFileName", save_as)
    ui.page(1)
    ui.click(ui.win.out_btn)
    assert ui.win.output == str(tmp_path / "新檔.xlsx") and ui.boxes == []
    before = ui.win.output = str(tmp_path / "其他.xlsx")
    (tmp_path / "新檔.xlsx").write_text("x")
    ui.answers = [False]
    ui.click(ui.win.out_btn)
    assert ui.win.output == before and "已經存在" in ui.boxes[0][1]
    ui.click(ui.win.mode.buttons["DATA_ONLY"])
    ui.click(ui.win.out_btn)
    assert asked == [False, False, True] and len(ui.boxes) == 1


# ============================ 設定面板 ============================
def test_panels_stay_inside_the_window(ui):
    """v3.3.1：獨立的強制回應視窗會使主視窗最小化後無法還原；故面板一律在主視窗內。"""
    ui.page(1)
    for opener in (ui.win.target_btn, ui.win.clean_btn, ui.win.about_link):
        ui.click(opener)
        panel = ui.panel()
        assert panel is not None and not panel.isWindow() and QApplication.activeModalWidget() is None
        assert panel.rect() == ui.win.rect() and not ui.win.out_btn.isEnabled()
        frame = panel.findChild(QWidget, "panel")
        ui.win.resize(900, 580)                             # 最小尺寸仍完整可見
        pump()
        assert panel.rect() == ui.win.rect() and ui.win.rect().contains(frame.geometry())
        QTest.keyClick(panel, Qt.Key_Escape)
        pump()
        assert ui.panel() is None and ui.win.out_btn.isEnabled()
    ui.click(ui.win.about_link)
    text = ui.texts(ui.panel())
    assert "僅獻給在PMS奮鬥的每一位" in text and "E09330" in text and "PySide6" in text                      # v3.1
    ui.click(ui.panel().close_btn)
    assert ui.panel() is None


def test_target_panel(ui):
    table = kit.load_module(kit.ENGINE).YEAR_TARGETS
    ui.page(1)
    ui.click(ui.win.target_btn)
    p = ui.panel()
    p.year.setText("2026")
    assert p.values[0].text() == f"{table['2026'][0]:.2f}"
    p.year.setText("2025")
    assert p.values[0].text() == f"{table['2025'][0]:.2f}", "換年度帶入該年預設值"
    for bad in ("abc", "6"):
        p.values[0].setText(bad)
        ui.click(p.ok_btn)
        assert ui.panel() is p and "1～5" in ui.boxes.pop()[1]
    p.values[0].setText("4.6")
    p.year.setText("20")
    ui.click(p.ok_btn)
    assert ui.panel() is p and "適用年度" in ui.boxes.pop()[1]
    p.year.setText("2026")
    assert p.values[0].text() == "4.6", "已手動修改的值不被年度切換蓋掉"
    QTest.keyClick(p.values[0], Qt.Key_Return)              # 輸入後按 Enter 等同確定
    pump()
    assert ui.win.targets == {"2026": [4.6, *table["2025"][1:]]} and "已自訂 2026 年目標值" in ui.texts()
    ui.click(ui.win.target_btn)
    p = ui.panel()
    p.year.setText("2025")
    assert p.values[0].text() == "4.60"
    ui.click(p.reset_btn)
    p.year.setText("2026")
    assert p.values[0].text() == f"{table['2026'][0]:.2f}"
    ui.click(p.cancel_btn)
    assert ui.win.targets["2026"][0] == 4.6, "取消後不變"
    ui.click(ui.win.target_btn)
    ui.click(ui.panel().reset_btn)
    ui.click(ui.panel().ok_btn)
    assert ui.win.targets is None and "使用預設目標值" in ui.texts()


def test_clean_panel(ui):
    ui.page(1)
    ui.click(ui.win.clean_mode.buttons["force"])
    original = ui.win.clean
    ui.click(ui.win.clean_btn)
    p = ui.panel()
    p.keep.setText("")
    ui.click(p.ok_btn)
    p.keep.setText("14 26")
    p.header.setText("0")
    ui.click(p.ok_btn)
    assert ui.panel() is p and ["題號" in ui.boxes[0][1], "大於 0" in ui.boxes[1][1]] == [True, True]
    p.header.setText("5")
    p.qcol.setText("")
    p.password.setText("pw ")
    p.cancel_btn.setFocus()
    QTest.keyClick(p.cancel_btn, Qt.Key_Return)             # 焦點在「取消」時按 Enter 是取消，不是確定
    pump()
    assert ui.win.clean is original and ui.panel() is None
    ui.click(ui.win.clean_btn)
    p = ui.panel()
    for field, text in ((p.keep, "14 26"), (p.header, "5"), (p.qcol, ""), (p.password, "pw ")):
        field.setText(text)
    ui.click(p.ok_btn)
    assert (ui.win.clean.keep, ui.win.clean.header, ui.win.clean.qcol, ui.win.clean.password) == ("14 26", "5", "題號", "pw ")
    assert "保留題號 14 26，標題第 5 列；已設檔案密碼" in ui.texts()
    ui.click(ui.win.clean_btn)
    p = ui.panel()
    assert p.password.displayText() != "pw "
    p.reveal.setChecked(True)
    assert p.password.displayText() == "pw "
    ui.click(p.reset_btn)
    assert (p.keep.text(), p.password.text(), p.save.isChecked()) == ("14 16 17 18 26", "", True)
    ui.click(p.cancel_btn)
    assert ui.win.clean.keep == "14 26"


# ============================ 執行：以替身檢查畫面 ============================
def test_guards_before_running(ui, fake, files):
    ui.start()
    assert "新增檔案" in ui.boxes.pop()[1] and not fake.calls
    ui.add(files[0])
    ui.page(1)
    ui.click(ui.win.mode.buttons["DATA_ONLY"])
    ui.answers = [False]
    ui.start()
    assert "不存在" in ui.boxes.pop()[1] and not fake.calls
    open(ui.win.output, "w").write("x")
    ui.win._set_targets({"2026": [4.6] * 7})
    ui.answers = [False]
    ui.start()
    assert "不會套用" in ui.boxes.pop()[1] and not fake.calls


def test_settings_reach_the_builder(ui, fake, files):
    ui.add(*files)
    ui.page(1)
    ui.click(ui.win.clean_mode.buttons["force"])
    ui.win._set_targets({"2026": [4.6] * 7})
    ui.win._set_clean(panels.CleanOptions(keep="14 26", header="5", password="pw", save=False))
    ui.start()
    ui.finish()
    (call,) = fake.calls
    assert call["files"] == [str(f) for f in files] and (call["mode"], call["clean"]) == ("FULL", "force")
    assert call["targets"] == {"2026": [4.6] * 7}
    assert call["options"] == {"keep": "14 26", "header": "5", "qcol": "題號", "subitems": False, "password": "pw",
                               "save": False, "savedir": panels.CleanOptions.savedir}


def test_run_button_follows_the_state(ui, fake, files):
    """v3.7：開始產生 → 暫停＋停止 → 完成(按下歸零)；失敗或停止 → 重新產生。"""
    assert ui.buttons() == ["開始產生"]
    ui.add(files[0])
    fake.go = False
    ui.start()
    assert ui.buttons() == ["暫停", "停止"] and not ui.win.add_btn.isEnabled()
    assert not ui.rows()[0].remove_btn.isVisible()
    fake.go = True
    ui.finish()
    assert ui.buttons() == ["完成"] and "匯出完成" in ui.texts() and ui.win.bar.value == 1 and not ui.win.log.isVisible()
    assert ui.win.open_link.isVisible() and "共用 " in ui.texts()
    ui.click(ui.win.run_button.run)
    assert ui.buttons() == ["開始產生"] and "就緒" in ui.texts() and ui.win.bar.value == 0 and not ui.win.open_link.isVisible()
    ui.start()
    ui.finish()
    ui.add(files[1])                                        # 完成後換檔案 → 自動歸零
    assert ui.buttons() == ["開始產生"]
    fake.error = "壞掉了"
    ui.start()
    ui.finish()
    assert ui.buttons() == ["重新產生"] and "未完成" in ui.texts() and "[錯誤] 壞掉了" in ui.win.log.toPlainText()
    assert ui.win.log.isVisible() and not ui.win.open_link.isVisible()
    ui.win.show_log(False)
    fake.error, fake.go = None, False
    ui.start()
    ui.click(ui.win.run_button.stop)
    ui.finish()
    assert ui.buttons() == ["重新產生"] and "已停止" in ui.texts() and not ui.win.log.isVisible()
    assert "[錯誤]" not in ui.win.log.toPlainText()
    assert {title for title, _text in ui.boxes} == {"匯出檔已存在"}, "v3.3.1：完成時不跳出訊息框；只在開始前確認覆蓋"


def test_warnings_open_the_log(ui, fake, files):
    fake.warn = True
    ui.add(files[0])
    ui.start()
    ui.finish()
    assert ui.win.log.isVisible() and "提醒（⚠）" in ui.texts()


def test_missing_output_counts_as_failure(ui, fake, files):
    fake.create = False
    ui.add(files[0])
    ui.start()
    ui.finish()
    assert ui.buttons() == ["重新產生"] and "找不到輸出檔" in ui.win.log.toPlainText()


def test_time_and_animation_while_waiting(ui, fake, files):
    """v3.3：等待期間有剩餘時間與動畫；暫停時停住，且暫停的時間不計入。"""
    ui.add(files[0])
    fake.go = False
    ui.start()
    assert "正在估算剩餘時間" in ui.texts() and ui.win.steps[2].busy and ui.win.bar.moving
    ui.win.started -= 100                                   # 假裝已執行 100 秒
    until(lambda: "約剩" in ui.win.note.text())
    assert ui.win.note.text().startswith("已用 1 分 40 秒")
    ui.click(ui.win.run_button.pause)
    until(lambda: "暫停" in ui.win.status.text())
    assert ui.buttons() == ["繼續", "停止"] and not ui.win.steps[2].busy and not ui.win.bar.moving
    ui.win.held -= 50
    ui.win.started -= 50                                    # 假裝暫停了 50 秒
    ui.click(ui.win.run_button.pause)
    pump(0.2)
    assert ui.win.note.text().startswith("已用 1 分 40 秒") and ui.win.steps[2].busy


def test_closing_while_running_asks_first(ui, fake, files):
    ui.add(files[0])
    fake.go = False
    ui.start()
    ui.answers = [False]
    ui.win.close()
    assert ui.win.isVisible() and ui.boxes[-1][0] == "仍在產生中"
    ui.click(ui.win.run_button.stop)
    ui.finish()
    count = len(ui.boxes)
    ui.win.close()
    assert not ui.win.isVisible() and len(ui.boxes) == count


def test_open_folder(ui, fake, files):
    ui.add(files[0])
    ui.start()
    ui.finish()
    opened = []
    ui.patch.setattr(runner, "open_folder", lambda p: opened.append(p) or len(opened) == 1)
    ui.click(ui.win.open_link)
    assert opened == [ui.win.output] and ui.boxes == []
    ui.click(ui.win.open_link)
    assert "手動前往" in ui.boxes[0][1]


# ============================ 執行：真正的背景程序 ============================
def test_generate_update_and_failure(ui, tmp_path):
    a, b, bad = (tmp_path / n for n in ("a.xlsx", "b.xlsx", "bad.xlsx"))
    kit.write_export(a, kit.random_surveys(1, 1500))
    kit.write_export(b, kit.random_surveys(5001, 60, 2, months=(6,)))
    bad.write_text("x")
    ui.add(a)
    ui.win._set_targets({"2026": [4.6, 4.49, 4.29, 4.29, 4.41, 4.49, 4.29]})
    ui.start()
    beats, seen = [time.monotonic()], []
    while ui.win.running:
        QApplication.processEvents()
        time.sleep(0.005)
        beats.append(time.monotonic())
        seen.append(ui.win.current)
    assert max(y - x for x, y in zip(beats, beats[1:])) < 1.5, "v3.3：產生期間介面停住"
    assert seen == sorted(seen) and len(set(seen)) > 5 and ui.buttons() == ["完成"]
    ui.win._set_targets(None)
    ui.win.set_files([str(b)])
    ui.page(1)
    ui.click(ui.win.mode.buttons["DATA_ONLY"])
    ui.start()
    ui.finish()
    assert ui.buttons() == ["完成"] and "增量更新" in ui.win.log.toPlainText()
    wb = openpyxl.load_workbook(ui.win.output)
    assert wb["年度目標達成"]["C22"].value == 4.6 and "2026年6月" in wb["年度目標達成"]["B2"].value
    ui.win.set_files([str(b), str(bad), str(a)])
    ui.start()
    ui.finish()
    assert ui.buttons() == ["重新產生"] and "bad.xlsx" in ui.win.log.toPlainText() and ui.boxes == []
    assert ui.states() == ["done", "failed", "idle"]


def test_pause_resume_and_stop_for_real(ui, tmp_path):
    big = kit.write_export(tmp_path / "big.xlsx", kit.random_surveys(1, 9000))
    out = tmp_path / "報表.xlsx"
    out.write_text("原本的報表", encoding="utf-8")
    ui.add(big)
    ui.start()
    until(lambda: ui.win.target > 0.05)
    ui.click(ui.win.run_button.pause)
    until(lambda: "已暫停" in ui.win.status.text())
    at = ui.win.target
    pump(1)
    assert ui.win.target == at
    ui.click(ui.win.run_button.pause)
    until(lambda: ui.win.target > at)
    ui.click(ui.win.run_button.stop)
    ui.finish(20)
    assert "已停止" in ui.texts() and out.read_text(encoding="utf-8") == "原本的報表"


# ============================ 覆核時找到的問題 ============================
def test_removing_files_keeps_the_scroll_position(ui, tmp_path):
    """在同一位置連續按 ✕，依序移除該處的檔案，清單不可跳到最底。"""
    paths = [tmp_path / f"m{i:02d}.xlsx" for i in range(40)]
    for p in paths:
        p.write_text("x")
    ui.win.resize(900, 580)
    ui.add(*paths)
    x = ui.rows()[5].remove_btn
    at = x.mapTo(ui.win, x.rect().center())
    for gone in ("m05.xlsx", "m06.xlsx", "m07.xlsx"):
        QTest.mouseClick(ui.win.childAt(at), Qt.LeftButton)
        pump()
        assert gone not in ui.names() and ui.win.scroll.verticalScrollBar().value() == 0
    assert len(ui.names()) == 37


def test_missing_source_files_leave_the_list(ui, fake, files):
    ui.add(*files)
    files[0].unlink()
    ui.start()
    assert "a.xlsx" in ui.boxes.pop()[1] and ui.names() == ["b.xlsx"] and not fake.calls
    fake.error, fake.go = "x", False
    ui.start()
    files[1].write_text("x" * 5000)                         # 執行期間檔案改變 → 結束後更新大小
    fake.go = True
    ui.finish()
    assert ui.buttons() == ["重新產生"] and ui.win.grid.tiles[0].size_text == "4.9 KB"


def test_double_click_does_not_hit_the_next_button(ui, fake, files):
    ui.win.run_button.guard = 0.5
    ui.win.run_button.changed = 0
    ui.add(files[0])
    fake.go = False
    for spot in (0.25, 0.75):                               # 分別落在「暫停」與「停止」的位置
        r = ui.win.run_button
        at = r.mapTo(ui.win, QPoint(int(r.width() * spot), r.height() // 2))
        for _ in range(2):
            QTest.mouseClick(ui.win.childAt(at), Qt.LeftButton)
            pump(0.05)
        assert ui.win.running and ui.win.held is None and ui.win.control.stop_at is None
        fake.go = True
        ui.finish()
        r.changed = 0
        count = len(fake.calls)
        for _ in range(2):                                  # 連按「完成」只歸零，不會再產生一次
            QTest.mouseClick(ui.win.childAt(at), Qt.LeftButton)
            pump(0.05)
        assert ui.buttons() == ["開始產生"] and len(fake.calls) == count
        r.changed, fake.go = 0, False


def test_keyboard_only(ui, fake, files):
    """Tab 順序與畫面一致；Enter 可按下按鈕；焦點留在合理的位置。"""
    ui.add(*files)
    ui.win.activateWindow()
    ui.win.clear_btn.setFocus()
    seen = []
    for _ in range(5):
        seen.append(ui.win.focusWidget())
        QTest.keyClick(ui.win.focusWidget(), Qt.Key_Tab)
    assert seen == [ui.win.clear_btn, ui.win.add_btn, *(r.remove_btn for r in ui.rows()), ui.win.run_button.run]
    ui.win.steps[1].setFocus()
    QTest.keyClick(ui.win.steps[1], Qt.Key_Return)
    pump(0.3)
    ui.win.clean_btn.setFocus()
    QTest.keyClick(ui.win.clean_btn, Qt.Key_Return)
    pump()
    QTest.keyClick(ui.panel(), Qt.Key_Escape)
    pump()
    assert ui.win.focusWidget() is ui.win.clean_btn
    fake.go = False
    ui.win.run_button.run.setFocus()
    QTest.keyClick(ui.win.run_button.run, Qt.Key_Return)
    pump()
    assert ui.win.running and ui.win.focusWidget() is ui.win.run_button.pause
    fake.go = True
    ui.finish()
    assert ui.win.focusWidget() is ui.win.run_button.run


def test_log_keeps_selection_and_position(ui):
    ui.win.show_log(True)
    for i in range(100):
        ui.win.logged.emit(f"第 {i} 行\n")
    pump()
    bar = ui.win.log.verticalScrollBar()
    assert bar.value() == bar.maximum()
    ui.win.log.selectAll()
    bar.setValue(3)
    ui.win.logged.emit("新的一行\n")
    pump()
    assert "第 99 行" in ui.win.log.textCursor().selectedText() and bar.value() == 3


@pytest.mark.parametrize("area", [(0, 0, 1920, 1040), (0, 0, 960, 492), (0, 0, 910, 464), (1920, 40, 1366, 728)])
def test_window_always_fits_the_screen(ui, area):
    """高縮放比例或小螢幕：標題列與執行區都要在螢幕內。"""
    area = QRect(*area)
    ui.win.place(area)
    pump()
    frame = ui.win.geometry().adjusted(0, 0, 0, 32)          # 加上標題列高度
    assert area.contains(QRect(ui.win.pos(), frame.size()))
    r = ui.win.run_button
    assert ui.win.rect().contains(r.mapTo(ui.win, r.rect().bottomRight()))


def test_images_follow_the_screen_scale(ui, monkeypatch):
    logo = ui.win.findChildren(widgets.ImageLabel)[0]
    monkeypatch.setattr(widgets, "picture", lambda name, height, widget: widgets.QPixmap(7, 7))
    QApplication.sendEvent(logo, QEvent(QEvent.DevicePixelRatioChange))
    assert logo.pixmap().width() == 7


def test_program_errors_are_shown(ui):
    """打包後沒有主控台：按鈕發生錯誤時須看得到，不可毫無反應。"""
    for _ in range(2):
        try:
            raise ValueError("測試錯誤")
        except ValueError as e:
            ui.win.report_exception(type(e), e, None)
    assert ui.win.log.isVisible() and ui.win.log.toPlainText().count("ValueError: 測試錯誤") == 1


def test_closing_during_a_run_is_silent(ui, fake, files, capfd):
    ui.add(files[0])
    fake.go = False
    ui.start()
    ui.win.close()
    assert not ui.win.isVisible() and ui.win.closing
    fake.go = True
    pump(0.2)
    ui.win.running = False
    assert "Error" not in capfd.readouterr().err


# ============================ v4：玻璃質感介面 ============================
def test_steps_and_tiles_follow_the_run(ui, monkeypatch, tmp_path):
    """左側步驟與檔案方塊的狀態，與引擎實際進度一致；失敗時標示讀不到的那個檔案。"""
    paths = [tmp_path / n for n in ("全球顧客滿意度 (JAN2026)_cleaned.xlsx", "DataExport (12).xlsx", "c.xlsx")]
    for p in paths:
        p.write_text("x")
    steps, tell = lambda: [s.state for s in ui.win.steps], {}

    def run_build(files, output, *_a):
        tell["progress"] = _a[5]
        while "end" not in tell:
            time.sleep(0.01)
        if tell.pop("end") == "bad":
            raise RuntimeError("讀不到")
        open(output, "w").write("x")
    monkeypatch.setattr(runner, "run_build", run_build)
    assert steps() == ["now", "todo", "todo"]
    ui.add(*paths)
    assert [t.title for t in ui.win.grid.tiles] == ["JAN 2026", "DataExport (12)", "c"]
    ui.page(1)
    assert steps() == ["done", "now", "todo"] and ui.win.out_btn.isVisible() and not ui.win.grid.isVisible()
    for result, last, marks in (("bad", "now", ["done", "failed", "idle"]), ("ok", "done", ["done"] * 3)):
        ui.start()
        assert steps() == ["done", "done", "now"] and ui.win.grid.isVisible() and set(ui.states()) == {"idle"}
        until(lambda: "progress" in tell)
        tell["progress"](0.3, "讀取資料檔（2/3）")
        pump(0.1)
        assert ui.states() == ["done", "active", "idle"] and ui.win.steps[2].text_ == "讀取資料檔（2/3）"
        if result == "ok":
            tell["progress"](0.8, "建立分析頁籤")
            pump(0.1)
        tell["end"] = result
        ui.finish()
        assert ui.states() == marks and steps() == ["done", "done", last]
        del tell["progress"]
    ui.click(ui.win.run_button.run)
    assert set(ui.states()) == {"idle"} and steps() == ["now", "todo", "todo"]


def test_log_button_switches_back_and_forth(ui):
    ui.click(ui.win.log_btn)
    assert ui.win.log.isVisible() and ui.win.log_btn.isChecked()
    ui.click(ui.win.log_btn)
    assert not ui.win.log.isVisible() and not ui.win.log_btn.isChecked() and ui.win.add_btn.isVisible()


def test_animation_does_not_recompute_the_background(ui, fake, files, monkeypatch):
    """模糊與陰影只在版面改變時計算；動畫期間重算會使畫面不流暢。"""
    ui.add(files[0])
    fake.go = False
    ui.start()
    pump(0.3)
    count = []
    real = widgets.Backdrop._compose
    monkeypatch.setattr(widgets.Backdrop, "_compose", lambda self, *a: count.append(a) or real(self, *a))
    pump(0.5)
    assert count == []
    ui.win.resize(1000, 650)
    pump(0.3)
    assert count


def test_focus_outline_only_for_keyboard_users(ui):
    run = ui.win.run_button.run
    ui.win.activateWindow()
    assert ui.win.focusWidget() is ui.win.add_btn and not ui.win.add_btn.property("keys"), "剛開啟時不顯示外框"
    ui.win.show_page(window.SETTINGS)                       # 有焦點的按鈕隱藏，焦點自動移走
    pump()
    assert not ui.win.focusWidget().property("keys")
    ui.win.show_page(window.FILES)
    widgets.Keys.used = True                                # 先前用過鍵盤
    QTest.mousePress(run, Qt.LeftButton)
    assert not run.property("keys")
    QTest.mouseRelease(run, Qt.LeftButton, pos=QPoint(-50, -50))
    ui.win.add_btn.setFocus()
    QTest.keyClick(ui.win.add_btn, Qt.Key_Tab)
    assert ui.win.focusWidget() is run and run.property("keys")


def test_empty_hint_leaves_no_trace(ui, files):
    """grab() 會整個重畫而看不出殘影，故比對螢幕上實際的內容與重畫後的內容。"""
    def screen():
        return ui.win.screen().grabWindow(ui.win.winId()).toImage()
    for change in (lambda: ui.win.set_files(map(str, files)), lambda: ui.win.set_files([])):
        change()
        pump(0.3)
        shown = screen()
        ui.win.repaint()
        pump()
        assert shown == screen()


@pytest.mark.parametrize("name,title", [
    ("DataExportAPR2026.xlsx", "APR 2026"), ("全球顧客滿意度 (NOV2026)_cleaned.xlsx", "NOV 2026"), ("滿意度dec_2026.xlsx", "DEC 2026"),
    ("SummAR2026.xlsx", "SummAR2026"), ("DataExport (12).xlsx", "DataExport (12)")])
def test_tile_title(ui, tmp_path, name, title):
    (tmp_path / name).write_text("x")
    ui.add(tmp_path / name)
    assert ui.win.grid.tiles[0].title == title


def test_clearing_after_a_failure_starts_over(ui, fake, files):
    fake.error = "x"
    ui.add(files[0])
    ui.start()
    ui.finish()
    ui.win.set_files([])
    assert ui.buttons() == ["開始產生"] and [s.state for s in ui.win.steps] == ["now", "todo", "todo"]


def test_settings_text_is_readable_in_a_small_window(ui):
    ui.win.resize(900, 580)
    ui.page(1)
    pump(0.3)
    for name in ("mode", "target", "clean"):
        d = ui.win.cards[name].description
        assert d.fontMetrics().horizontalAdvance(d.text()) <= d.width(), d.text()


def test_holding_enter_removes_one_file(ui, files):
    ui.add(*files)
    x = ui.rows()[0].remove_btn
    x.setFocus()
    QApplication.sendEvent(x, QKeyEvent(QEvent.KeyPress, Qt.Key_Return, Qt.NoModifier, "", True))
    assert len(ui.names()) == 2
    QTest.keyClick(x, Qt.Key_Return)
    assert len(ui.names()) == 1


def test_tab_order_on_settings_and_return_from_log(ui):
    ui.win.activateWindow()
    ui.page(1)
    ui.win.out_btn.setFocus()
    seen = []
    for _ in range(12):
        seen.append(ui.win.focusWidget())
        QTest.keyClick(ui.win.focusWidget(), Qt.Key_Tab)
    order = [ui.win.out_btn, ui.win.target_btn, ui.win.clean_btn, ui.win.run_button.run]
    assert [w for w in seen if w in order][:4] == order
    ui.click(ui.win.log_btn)
    ui.click(ui.win.log_btn)
    assert ui.win.out_btn.isVisible()


def test_page_switching_leaves_nothing_behind(ui):
    for i in range(60):
        ui.win.show_page(i % 3)
        QApplication.processEvents()
    pump(0.4)
    assert not ui.win.pages.findChildren(QPropertyAnimation)
    assert all(ui.win.pages.widget(i).graphicsEffect() is None for i in range(3))


def test_default_locations(app):
    """匯出檔與清理檔預設放在公司共用的滿意度資料庫。"""
    base = r"\\omdfile\omd\PMS\17.WS服務檢討會-顧客滿意度與OCSS\01 全球滿意度彙整\01 顧客滿意度統計\滿意度資料庫"
    win = window.MainWindow()
    assert win.output == base + r"\EVA_旅客滿意度互動分析.xlsx" and win.clean.savedir == base + r"\RAW DATA"
    win.deleteLater()


def test_unusable_output_is_reported_before_the_work(ui, monkeypatch, tmp_path):
    """沒連上公司網路、匯出檔被別人開啟：開始時就說明原因，不可處理完才失敗。"""
    ui.add(kit.write_export(tmp_path / "a.xlsx", kit.random_surveys(1, 50)))
    ui.win.output = str(tmp_path / "沒有這個資料夾" / "報表.xlsx")
    ui.start()
    ui.finish(20)
    log = ui.win.log.toPlainText()
    assert ui.buttons() == ["重新產生"] and "公司網路" in log and "讀取" not in log
    assert not (tmp_path / "沒有這個資料夾").exists()
    locked = tmp_path / "報表.xlsx"
    locked.write_bytes(b"old")
    real = open

    def busy(path, mode="r", *a, **k):
        if str(path) == str(locked) and mode != "rb":
            raise PermissionError(13, "in use")
        return real(path, mode, *a, **k)
    monkeypatch.setattr(runner, "open", busy, raising=False)
    ui.win.output = str(locked)
    ui.start()
    ui.finish(20)
    assert "Excel 開啟" in ui.win.log.toPlainText() and locked.read_bytes() == b"old"


def test_rebuild_asks_before_replacing(ui, fake, files, tmp_path):
    """匯出檔是共用檔案：重建前先確認才覆蓋；在「變更…」已同意過的不重複詢問。"""
    ui.add(files[0])
    ui.start()
    ui.finish()
    assert ui.boxes == [], "檔案不存在時不詢問"
    ui.click(ui.win.run_button.run)
    ui.answers = [False]
    ui.start()
    assert not ui.win.running and len(fake.calls) == 1 and ui.buttons() == ["開始產生"]
    title, text = ui.boxes.pop()
    assert title == "匯出檔已存在" and ui.win.output in text and time.strftime("%Y/%m/%d") in text
    ui.start()
    ui.finish()
    assert len(fake.calls) == 2 and len(ui.boxes) == 1
    ui.boxes.clear()
    ui.patch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (ui.win.output, ""))
    ui.win.choose_output()                                  # 系統的另存視窗已詢問過
    for asked in (0, 1):
        ui.win.reset_progress()
        ui.start()
        ui.finish()
        assert len(ui.boxes) == asked
    ui.boxes.clear()
    ui.win.reset_progress()
    ui.win.mode.buttons["DATA_ONLY"].click()                # 僅更新本來就是接續既有檔案
    ui.start()
    ui.finish()
    assert ui.boxes == []


@pytest.mark.parametrize("close", [False, True])
def test_slow_network_folder_does_not_freeze_the_window(ui, fake, files, close):
    ui.add(files[0])
    ui.patch.setattr(runner, "modified_time", lambda p: time.sleep(1))
    seen = []
    timer = QTimer(interval=20)
    timer.timeout.connect(lambda: (seen.append((ui.win.status.text(), ui.win.content.isEnabled())),
                                   close and len(seen) == 20 and ui.win.close()))
    timer.start()
    ui.start()
    timer.stop()
    assert seen.count(("正在確認匯出位置…", False)) > 10
    if close:
        assert not ui.win.running and not fake.calls
        pump(0.8)
    else:
        ui.finish()
        assert ui.buttons() == ["完成"] and ui.win.content.isEnabled()


def test_selection_slides_to_the_new_option(ui):
    """改選時綠色滑塊滑過去，而不是直接跳過去；途中再改選也由當下位置接續。"""
    ui.page(1)
    pump(0.3)
    seg = ui.win.clean_mode
    first, last = (seg.buttons[k].geometry().x() for k in ("auto", "off"))
    assert seg.slider.x() == first and (seg.slider.top(), seg.slider.bottom()) == (3, seg.height() - 3), "上下留白一致"
    seen = []
    seg._slide.valueChanged.connect(lambda r: seen.append(r.x()))
    QTest.mouseClick(seg.buttons["off"], Qt.LeftButton)
    assert seg.value() == "off", "設定立即生效，不等動畫"
    pump(0.4)
    assert seen == sorted(seen) and sum(first < x < last for x in seen) >= 4 and seg.slider.x() == last
    QTest.mouseClick(seg.buttons["auto"], Qt.LeftButton)
    pump(0.08)
    at = seg.slider.x()
    seen.clear()
    QTest.mouseClick(seg.buttons["off"], Qt.LeftButton)
    assert first < at < last and abs(seg.slider.x() - at) < 20
    pump(0.4)
    assert seg.slider.x() == last
    ui.page(0)
    seg.buttons["force"].click()                            # 看不見時直接就位
    assert seg.slider.x() == seg.buttons["force"].geometry().x()


def test_log_shows_code_rain_and_decodes_new_lines(ui):
    """處理記錄的瀑布效果：會動、新記錄先是代碼再變成文字；內容自始就是完整原文，看不見時不耗資源。"""
    log = ui.win.log
    ui.win.logged.emit("先前的記錄\n")
    assert not log.timer.isActive() and not log._starts
    ui.click(ui.win.log_btn)
    assert log.timer.isActive() and log._starts
    pump(1.2)
    assert not log._starts, "解碼後不再覆蓋文字"
    before = log.viewport().grab().toImage()
    pump(0.4)
    assert before != log.viewport().grab().toImage()
    log.rain.paint = lambda *a: None                        # 只留文字，檢查覆蓋與顏色
    ui.win.logged.emit("一般記錄 ABCDEFG\n　⚠ 提醒\n[錯誤] 壞掉了\n")
    assert "一般記錄 ABCDEFG\n　⚠ 提醒\n[錯誤] 壞掉了" in log.toPlainText()
    hidden = log.viewport().grab().toImage()
    pump(1.2)
    shown = log.viewport().grab().toImage()
    assert hidden != shown and shown == log.viewport().grab().toImage()
    colours = {shown.pixelColor(x, y).name().upper() for x in range(shown.width()) for y in range(min(120, shown.height()))}
    assert {matrix.BACK, matrix.TEXT, matrix.WARNING, matrix.ERROR} <= colours
    ui.click(ui.win.log_btn)
    assert not log.timer.isActive()


def test_a_long_log_is_readable_within_a_second(ui):
    """一次出現大量記錄(如失敗時自動開啟)也要很快就能閱讀。"""
    ui.win.show_log(True)
    ui.win.logged.emit("".join(f"第 {i} 行\n" for i in range(500)))
    pump(1.3)
    assert not ui.win.log._starts and ui.win.log.verticalScrollBar().value() == ui.win.log.verticalScrollBar().maximum()


def test_done_badge_draws_itself(ui, fake, files):
    """完成徽章：出現過程會動，最後是完整的勾勾；歸零或重新產生時消失。"""
    ui.add(files[0])
    assert not ui.win.badge.isVisible() and ui.win.run_button.run.icon().isNull()
    ui.start()
    ui.finish()
    look = lambda: (ui.win.badge.grab().toImage(), ui.win.run_button.run.icon().pixmap(28, 28).toImage())
    early = look()
    pump(0.8)
    final = look()
    assert ui.win.badge.isVisible() and all(a != b for a, b in zip(early, final))
    white, green = QColor("white"), QColor(widgets.ACCENT)
    assert final[0].pixelColor(12, 17) == white and final[1].pixelColor(12, 17) == green, "勾勾的轉折處"
    ui.click(ui.win.run_button.run)
    assert not ui.win.badge.isVisible() and ui.win.run_button.run.icon().isNull()
