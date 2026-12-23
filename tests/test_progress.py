# -*- coding: utf-8 -*-
"""v3.3：真實進度、背景程序。以前進度會卡住、儲存時介面停住、背景程序中止時沒有訊息。"""
import os
import sys
import time

import pytest

import evakit as kit
from evakit import random_surveys


def checked(events, total, limit=0.25):
    """進度只增不減、介於 0~1，且不會長時間停住。"""
    times, ratios = [t for t, _, _ in events], [r for _, r, _ in events]
    assert all(0 <= r <= 1 for r in ratios) and ratios == sorted(ratios)
    assert ratios[0] == 0 and ratios[-1] > 0.85
    gaps = [b - a for a, b in zip([0] + times, times + [total])]
    assert max(gaps) < max(limit * total, 0.3), f"最長 {max(gaps):.1f} 秒沒有更新(共 {total:.1f} 秒)"
    return list(dict.fromkeys(s for _, _, s in events))


@pytest.mark.slow
@pytest.mark.parametrize("fast, size", [(True, 14000), (False, 1400)], ids=["fast", "compatible"])
def test_progress_keeps_moving_through_every_stage(tmp_path, monkeypatch, fast, size):
    """只計引擎本身的 CPU 時間(不含產生測試檔)，避免電腦忙碌時誤判。"""
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", fast)

    def run(files, mode="FULL"):
        events, t0 = [], time.process_time()
        kit.run_engine(files, tmp_path / "o.xlsx", mode,
                       progress=lambda r, s: events.append((time.process_time() - t0, r, s)))
        return checked(events, time.process_time() - t0, 0.4 if fast else 0.25)       # 快速模式整個過程僅數秒，每張工作表回報一次
    a, b, c = (kit.write_export(tmp_path / f"{i}.xlsx", s) for i, s in enumerate((
        random_surveys(1, size, 1), random_surveys(50001, size // 2, 2, months=(6,)), random_surveys(90001, size // 2, 3, months=(7,)))))
    assert run([a, b]) == ["讀取資料檔（1/2）", "讀取資料檔（2/2）", "建立分析頁籤", "儲存 Excel 檔"]
    assert run([c], "DATA_ONLY") == ["讀取資料檔（1/1）", "讀取既有匯出檔", "併入新資料", "儲存 Excel 檔"]


@pytest.mark.slow
def test_progress_recovers_when_the_report_needs_compatible_mode(tmp_path):
    """既有報表含註解時改用相容模式：進度須重新計數，不可一開始就停在該階段的終點。"""
    import openpyxl
    a = kit.write_export(tmp_path / "a.xlsx", random_surveys(1, 1500))
    b = kit.write_export(tmp_path / "b.xlsx", random_surveys(5001, 100, months=(7,)))
    out = tmp_path / "o.xlsx"
    kit.run_engine(a, out)
    wb = openpyxl.load_workbook(out)
    wb["滿意度明細"]["B3"].comment = openpyxl.comments.Comment("備註", "me")
    wb.save(out)
    events, t0 = [], time.process_time()
    kit.run_engine(b, out, "DATA_ONLY", progress=lambda r, s: events.append((time.process_time() - t0, r, s)))
    checked(events, time.process_time() - t0, 0.3)


def test_progress_hooks_are_removed_afterwards(build):
    """進度掛在 openpyxl 的逐列函式上；結束後(含失敗)須還原。"""
    from openpyxl.worksheet._reader import WorkSheetParser
    from openpyxl.worksheet._writer import WorksheetWriter
    before = WorkSheetParser.parse_row, WorksheetWriter.write_row
    build(random_surveys(1, 10), progress=lambda r, s: None)
    with pytest.raises(ValueError):
        build(random_surveys(1, 10), progress=lambda r, s: None, EVA_TARGETS="x")
    assert (WorkSheetParser.parse_row, WorksheetWriter.write_row) == before


# ============================ GUI 的 run_build：獨立程序 ============================
@pytest.fixture
def gui(monkeypatch):
    monkeypatch.syspath_prepend(str(kit.ROOT))
    monkeypatch.delitem(sys.modules, "build_dashboard", raising=False)
    monkeypatch.setattr(sys, "dont_write_bytecode", True)
    yield kit.load_module(kit.RUNNER, "eva_runner")
    sys.modules.pop("build_dashboard", None)


def test_build_runs_outside_the_gui_process(gui, tmp_path, monkeypatch):
    """儲存時若與介面同一程序，畫面會停住；密碼也不得留在介面程序的環境變數。"""
    import build_dashboard
    monkeypatch.setattr(build_dashboard, "main", lambda: pytest.fail("引擎不得在介面程序內執行"))
    src, out, log, prog = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 30)), tmp_path / "o.xlsx", [], []
    env = dict(os.environ)
    gui.run_build([src], str(out), "FULL", "off", {"password": "secret", "save": False}, log.append,
                  {"2026": [4.5, None, 4, 4, 4, 4, 4]}, lambda r, s: prog.append((r, s)))
    assert dict(os.environ) == env
    text = "".join(log)
    assert "已儲存" in text and "已輸入密碼=是" in text and "secret" not in text
    assert prog[-1][1] == "儲存 Excel 檔"
    same = tmp_path / "same.xlsx"
    kit.run_engine(src, same, EVA_TARGETS='{"2026":[4.5,null,4,4,4,4,4]}')
    assert kit.diff(kit.snapshot(out), kit.snapshot(same)) == []


def test_update_mode_counts_as_success(gui, tmp_path):
    """DATA_ONLY 以 sys.exit(0) 結束，不得被當成失敗。"""
    src, out = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 10)), str(tmp_path / "o.xlsx")
    for mode in ("FULL", "DATA_ONLY"):
        gui.run_build([src], out, mode, "off", {"save": False})


def test_engine_error_reaches_the_gui(gui, tmp_path):
    (tmp_path / "bad.xlsx").write_text("x")
    with pytest.raises(RuntimeError, match="bad.xlsx"):
        gui.run_build([str(tmp_path / "bad.xlsx")], str(tmp_path / "o.xlsx"), "FULL", "auto", {"save": False})


def test_killed_background_process_gives_clear_message(tmp_path, monkeypatch):
    """背景程序意外中止(如記憶體不足)時須立刻回報，不得一直等待。"""
    (tmp_path / "EVA_GUI_copy.py").write_text(kit.RUNNER.read_text(encoding="utf-8"), encoding="utf-8")
    (tmp_path / "build_dashboard.py").write_text("import os\ndef run_job(conn, env, control=None):\n    conn.send(('log', 'x'))\n    os._exit(9)\n")
    monkeypatch.syspath_prepend(str(tmp_path))
    monkeypatch.delitem(sys.modules, "build_dashboard", raising=False)
    mod = kit.load_module(tmp_path / "EVA_GUI_copy.py", "eva_gui_copy")
    try:
        with pytest.raises(RuntimeError, match="意外中止"):
            mod.run_build(["a.xlsx"], "o.xlsx", "FULL")
    finally:
        sys.modules.pop("build_dashboard", None)


def test_clean_settings_reach_the_engine(gui, tmp_path):
    """介面的清理設定(一律清理、標題列、題號)必須真的傳到引擎。"""
    import openpyxl
    src = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 20), preface=("說明",))
    log = []
    gui.run_build([src], str(tmp_path / "o.xlsx"), "FULL", "force", {"keep": "14 26", "header": "2", "save": False}, log.append)
    assert "一律清理（標題第 2 列、保留題號 14/26" in "".join(log)
    faces = {c.value for c in openpyxl.load_workbook(tmp_path / "o.xlsx")["滿意度明細"]["L"][1:]}
    assert faces == {"報到櫃檯服務", "客艙清潔"}


# ============================ v3.7：暫停與停止 ============================
def engine_with_orders(tmp_path, monkeypatch, orders, writing_only=False):
    """在同一程序執行引擎，於第一次檢查時送出要求；回傳 (結果, 通知)。"""
    import multiprocessing
    mod = kit.load_module(kit.ENGINE)
    recv, send = multiprocessing.Pipe(duplex=False)
    seen, out = [], tmp_path / "o.xlsx"
    out.write_bytes(b"keep")
    src = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 40), preface=["CONFIDENTIAL"])

    def notify(kind, value):
        seen.append((kind, value))
        if writing_only and (kind, value) == ("writing", True):
            [send.send(o) for o in orders]
    if not writing_only:
        [send.send(o) for o in orders]
    error = None
    with kit.engine_env(EVA_INPUT_FILES=src, EVA_OUTPUT_FILE=str(out), EVA_UPDATE_MODE="FULL", EVA_CLEAN="auto",
                        EVA_CLEAN_SAVE="1", EVA_CLEAN_SAVE_DIR=str(tmp_path / "raw")):
        with mod.report_progress(lambda r, s: None, recv, notify):
            try:
                mod.main()
            except mod.Stopped:
                error = "stopped"
    return error, seen, out.read_bytes(), tmp_path / "raw"


@pytest.mark.parametrize("fast", [True, False], ids=["fast", "compatible"])
def test_stop_leaves_every_file_untouched(tmp_path, monkeypatch, fast):
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", fast)
    error, seen, data, raw = engine_with_orders(tmp_path, monkeypatch, ["pause", "resume", "pause", "stop"])
    assert error == "stopped" and data == b"keep" and not raw.exists()
    assert seen == [("paused", True), ("paused", False), ("paused", True)]


@pytest.mark.parametrize("fast", [True, False], ids=["fast", "compatible"])
def test_stop_waits_until_the_file_is_written(tmp_path, monkeypatch, fast):
    """正在寫檔時按停止：寫完該檔才停，不留下寫到一半的檔案。"""
    import openpyxl
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", fast)
    error, _, data, raw = engine_with_orders(tmp_path, monkeypatch, ["stop"], writing_only=True)
    assert error == "stopped" and data == b"keep"
    saved, = raw.iterdir()
    assert openpyxl.load_workbook(saved).sheetnames == [kit.SAT_SHEET, kit.RSN_SHEET]


def test_unresponsive_process_is_ended(tmp_path, monkeypatch):
    """背景程序卡住(如開啟檔案無回應)：逾時後強制結束。"""
    (tmp_path / "EVA_GUI_copy.py").write_text(kit.RUNNER.read_text(encoding="utf-8"), encoding="utf-8")
    (tmp_path / "build_dashboard.py").write_text("import time\ndef run_job(conn, env, control=None):\n    time.sleep(60)\n")
    monkeypatch.syspath_prepend(str(tmp_path))
    monkeypatch.delitem(sys.modules, "build_dashboard", raising=False)
    try:
        mod = kit.load_module(tmp_path / "EVA_GUI_copy.py", "EVA_GUI_copy")
        control = mod.RunControl()
        control.FORCE_AFTER = 1
        control.stop()                                       # 啟動前就按停止也有效
        t0 = time.monotonic()
        with pytest.raises(mod.RunStopped):
            mod.run_build(["a.xlsx"], "o.xlsx", "FULL", control=control)
        assert time.monotonic() - t0 < 15
    finally:
        sys.modules.pop("build_dashboard", None)
