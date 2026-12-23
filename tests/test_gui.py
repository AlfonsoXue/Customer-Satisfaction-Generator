# -*- coding: utf-8 -*-
"""介面回歸測試：以真正的視窗操作。Linux 需 xvfb-run 或既有的 DISPLAY；都沒有時略過。"""
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

import evakit as kit

pytest.importorskip("customtkinter")
XVFB = shutil.which("xvfb-run")
HAS_DISPLAY = sys.platform in ("win32", "darwin") or os.environ.get("DISPLAY")
pytestmark = [pytest.mark.gui, pytest.mark.skipif(not (XVFB or HAS_DISPLAY), reason="沒有畫面，也沒有 xvfb-run")]


@pytest.fixture
def drive(tmp_path):
    def _run(scenario, timeout=240):
        cmd = [sys.executable, str(Path(__file__).with_name("gui_driver.py")), scenario, str(tmp_path)]
        if XVFB:
            cmd = [XVFB, "-a", "-s", "-screen 0 1300x920x24", *cmd]
        r = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace", timeout=timeout, cwd=tmp_path,
                           env={**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONDONTWRITEBYTECODE": "1"})
        lines = r.stdout.strip().splitlines()
        assert lines and lines[-1].startswith("{"), r.stdout[-2000:] + r.stderr[-3000:]
        got = json.loads(lines[-1])
        assert "例外" not in got, got["例外"]
        return got
    return _run


def test_icon_footer_and_resize(drive):
    got = drive("look")
    assert not got["套件覆蓋圖示"], "v3.0.1：CustomTkinter 會以自己的圖示蓋過長榮尾翼"
    footer = next(t for t in got["畫面文字"] if "最後更新" in t)
    assert "運航管理部客運運務課" in footer and "版本 v" in footer                                       # v3.1
    for size in ("760x570", "1100x800"):
        w, h, real_w, real_h = got[size]
        assert abs(w - real_w) <= 1 and abs(h - real_h) <= 1, "v3.3.1：<Configure> 綁定蓋掉了套件自己的處理"
        assert got[size + " 畫面"]


def test_panels_never_lock_the_main_window(drive):
    """v3.3.1：獨立的強制回應視窗會使主視窗最小化後無法從工作列還原。"""
    got = drive("panels")
    for name in ("目標值", "清理", "關於"):
        p = got[name]
        assert (p["面板"], p["獨立視窗"], p["鎖定"], p["還原"], p["Esc 關閉"]) == (True, 0, None, True, True), (name, p)
    about = " ".join(got["關於"]["文字"])
    assert "僅獻給在PMS奮鬥的每一位" in about and "E09330" in about                                    # v3.1


def test_target_panel(drive):
    got = drive("target_panel")
    table = kit.load_module(kit.ENGINE).YEAR_TARGETS
    assert got == {"預設": f"{table['2026'][0]:.2f}", "擋下錯誤值": True, "已改的值不被年度切換蓋掉": "4.6", "提示": True,
                   "重開": "4.60", "還原": f"{table['2026'][0]:.2f}", "換年度帶入": f"{table['2025'][0]:.2f}",
                   "取消後不套用": True}


def test_clean_panel_cancel_restores_values(drive):
    assert drive("clean_panel") == {"取消": True, "Esc": True}


def test_feedback_while_waiting_and_guards(drive):
    got = drive("feedback")
    shades, darkest = got["背景"]
    assert shades > 10 and darkest > 150, "v3.2：背景照片須看得見，且已淡化"
    assert got["移除後"] == ["b.xlsx"]
    assert got["擋下錯誤標題列"] and got["沒有既有檔"] == [True, False, 0]
    assert got["估算中"] and got["剩餘時間"] and got["轉圈"], "v3.3：等待期間須有剩餘時間與動畫"
    assert got["結束後"] == [True, True, False], "v3.0：有提醒時自動展開處理記錄"
    assert got["傳出的設定"] == [["b.xlsx"], "FULL", "force", "14 26", "5", None]
    assert got["沒有輸出檔"] == [True, False]


def test_generate_update_and_failure(drive, tmp_path):
    got = drive("run_full")
    assert "新增檔案" in got["未選檔"] and got["重複檔案略過"]
    assert got["執行中"] and got["關閉前詢問"] == ["仍在產生中"]                                       # v3.3
    assert got["顯示已用時間"] and got["進度"] == sorted(got["進度"]) and len(set(got["進度"])) > 5
    assert got["最長停頓"] < 1.5, "v3.3：產生期間介面停住"
    assert got["完成"] == [True, True, True, []], "v3.3.1：完成時不得跳出訊息框"
    assert got["開啟資料夾"]
    assert got["選檔時詢問覆蓋"] == [True, False], "v3.0：僅更新模式選取既有匯出檔時不應詢問覆蓋"
    assert len(got["提醒目標值不套用"]) == 1 and "不會套用" in got["提醒目標值不套用"][0]
    assert got["更新記錄"]
    assert got["失敗"] == [True, False, True, []] and got["閒置時直接關閉"]
    import openpyxl
    wb = openpyxl.load_workbook(tmp_path / "報表.xlsx")
    assert wb["年度目標達成"]["C22"].value == 4.6
    assert "2026年6月" in wb["年度目標達成"]["B2"].value


def test_run_button_pause_and_stop(drive):
    """v3.7：執行鈕依狀態變色換字；可暫停、繼續、停止；完成後按 ✓ 歸零。"""
    got = drive("run_states")
    (idle, orange), = got["閒置"].items()
    assert idle == "開始產生" and orange.upper() == "#D95F02"
    assert list(got["執行中"]) == ["暫停", "停止"] and set(got["暫停"]) == {"繼續", "停止"}
    assert got["暫停時不動"] is True and got["停止中"] and got["停止耗時"] < 10
    buttons, status, content, error = got["已停止"]
    assert list(buttons) == ["重新產生"] and status and content == "原本的報表" and not error
    assert got["暫停中停止"] == "原本的報表"
    buttons, *rest = got["完成"]
    assert list(buttons) == ["✓ 完成"] and rest == [True, True, True]
    assert got["歸零"] == [{"開始產生": orange}, True, False, False, 1], "只剩進度條底線"
    assert got["換檔歸零"] == [["開始產生"], True]
    buttons, status = got["失敗"]
    assert list(buttons) == ["重新產生"] and buttons["重新產生"] != orange and status
    assert got["重新產生"]
