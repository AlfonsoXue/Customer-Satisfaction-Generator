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
from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QColor  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication, QFileDialog, QLabel, QWidget  # noqa: E402

sys.path.insert(0, str(kit.ROOT))
from eva_gui import dialogs, panels, runner, widgets, window  # noqa: E402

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
        return [b.text() for b in (r.run, r.pause, r.stop) if b.isVisible()]

    def start(self):
        self.click(self.win.run_button.run)

    def finish(self, limit=120):
        until(lambda: not self.win.running, limit)
        pump()

    def rows(self):
        return [r for r in self.win.findChildren(window.FileRow) if r.isVisible()]

    def names(self):
        return [f["name"] for f in self.win.files]

    def texts(self, parent=None):
        return " ".join(w.text() for w in (parent or self.win).findChildren(QLabel) if w.isVisible())


@pytest.fixture(scope="session")
def app():
    a = QApplication.instance() or QApplication([])
    a.setStyle("Fusion")
    a.setStyleSheet(widgets.STYLE)
    return a


@pytest.fixture
def ui(app, monkeypatch, tmp_path):
    win = window.MainWindow()
    win.resize(860, 760)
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
@pytest.mark.parametrize("size", [(760, 570), (860, 760), (1500, 950)])
def test_layout_fits_at_every_size(ui, files, size):
    """所有控制項都在視窗內、文字不被切掉；放不下時設定區可捲動，執行區固定可見。"""
    ui.add(*files)
    ui.win.show_log(True)
    ui.win.resize(*size)
    pump(0.1)
    for w in (ui.win.run_button, ui.win.log, ui.win.about_link, ui.win.bar):
        at = w.mapTo(ui.win, w.rect().bottomRight())
        assert w.isVisible() and at.x() < size[0] and at.y() < size[1]
    for b in (ui.win.add_btn, ui.win.out_btn, *ui.win.mode.buttons.values(), *ui.win.clean_mode.buttons.values()):
        assert b.fontMetrics().horizontalAdvance(b.text()) < b.width(), b.text()
    ui.win.scroll.ensureWidgetVisible(ui.win.clean_btn)
    pump()
    assert not ui.win.clean_btn.visibleRegion().isEmpty()


def test_background_photo_and_footer(ui):
    """v3.2 背景照片看得見且已淡化；v3.1 頁尾顯示版本、單位與日期。"""
    image = ui.win.grab().toImage()
    pixels = [QColor(image.pixel(5, y)) for y in range(0, image.height(), 5)]
    assert len({p.rgb() for p in pixels}) > 10 and min(min(p.red(), p.green(), p.blue()) for p in pixels) > 140
    text = ui.texts()
    assert "運航管理部客運運務課" in text and "版本 v" in text and "最後更新" in text


def test_images_exist():
    for name in ("background.jpg", "icon.png", "logo.png", "file.png", "out.png", "mode.png", "target.png", "clean.png"):
        assert os.path.getsize(widgets.asset(name)) > 100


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
    for opener in (ui.win.target_btn, ui.win.clean_btn, ui.win.about_link):
        ui.click(opener)
        panel = ui.panel()
        assert panel is not None and not panel.isWindow() and QApplication.activeModalWidget() is None
        assert panel.rect() == ui.win.rect() and not ui.win.add_btn.isEnabled()
        frame = panel.findChild(QWidget, "panel")
        ui.win.resize(760, 570)                             # 最小尺寸仍完整可見
        pump()
        assert panel.rect() == ui.win.rect() and ui.win.rect().contains(frame.geometry())
        QTest.keyClick(panel, Qt.Key_Escape)
        pump()
        assert ui.panel() is None and ui.win.add_btn.isEnabled()
    ui.click(ui.win.about_link)
    text = ui.texts(ui.panel())
    assert "僅獻給在PMS奮鬥的每一位" in text and "E09330" in text and "PySide6" in text                      # v3.1
    ui.click(ui.panel().close_btn)
    assert ui.panel() is None


def test_target_panel(ui):
    table = kit.load_module(kit.ENGINE).YEAR_TARGETS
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
    QTest.keyClick(p.cancel_btn, Qt.Key_Return)             # 焦點在「取消」時按 Enter 不可變成確定
    pump()
    assert ui.win.clean is original
    if ui.panel():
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
    """v3.7：開始產生 → 暫停＋停止 → ✓ 完成(按下歸零)；失敗或停止 → 重新產生。"""
    assert ui.buttons() == ["開始產生"]
    ui.add(files[0])
    fake.go = False
    ui.start()
    assert ui.buttons() == ["暫停", "停止"] and not ui.win.add_btn.isEnabled()
    assert not ui.rows()[0].remove_btn.isEnabled()
    fake.go = True
    ui.finish()
    assert ui.buttons() == ["✓ 完成"] and "✓ 匯出完成" in ui.texts() and ui.win.bar.value == 1 and ui.win.log.isHidden()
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
    assert ui.buttons() == ["重新產生"] and "已停止" in ui.texts() and ui.win.log.isHidden()
    assert "[錯誤]" not in ui.win.log.toPlainText() and ui.boxes == [], "v3.3.1：完成時不跳出訊息框"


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
    assert "正在估算剩餘時間" in ui.texts() and ui.win.spinner.isVisible() and ui.win.bar.moving
    ui.win.started -= 100                                   # 假裝已執行 100 秒
    until(lambda: "約剩" in ui.win.note.text())
    assert ui.win.note.text().startswith("已用 1 分 40 秒")
    ui.click(ui.win.run_button.pause)
    until(lambda: "暫停（" in ui.win.status.text())
    assert ui.buttons() == ["繼續", "停止"] and not ui.win.spinner.isVisible() and not ui.win.bar.moving
    ui.win.held -= 50
    ui.win.started -= 50                                    # 假裝暫停了 50 秒
    ui.click(ui.win.run_button.pause)
    pump(0.2)
    assert ui.win.note.text().startswith("已用 1 分 40 秒") and ui.win.spinner.isVisible()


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
    assert seen == sorted(seen) and len(set(seen)) > 5 and ui.buttons() == ["✓ 完成"]
    ui.win._set_targets(None)
    ui.win.set_files([str(b)])
    ui.click(ui.win.mode.buttons["DATA_ONLY"])
    ui.start()
    ui.finish()
    assert ui.buttons() == ["✓ 完成"] and "增量更新" in ui.win.log.toPlainText()
    wb = openpyxl.load_workbook(ui.win.output)
    assert wb["年度目標達成"]["C22"].value == 4.6 and "2026年6月" in wb["年度目標達成"]["B2"].value
    ui.win.set_files([str(bad)])
    ui.start()
    ui.finish()
    assert ui.buttons() == ["重新產生"] and "bad.xlsx" in ui.win.log.toPlainText() and ui.boxes == []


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
