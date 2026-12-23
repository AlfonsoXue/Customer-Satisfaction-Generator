# -*- coding: utf-8 -*-
"""v3.6：2026/12 起的新版匯出格式(旅客資料獨立成「基本資料頁籤」)可直接匯入。"""
import zipfile

import openpyxl
import pytest

import evakit as kit
from evakit import random_surveys, survey, write_export, write_new_export

pytestmark = pytest.mark.filterwarnings("error::FutureWarning", "error::DeprecationWarning")      # 警告會出現在使用者的處理記錄
DATA = random_surveys(1, 60, 5, months=(11, 12), cities=("TPE", "NRT", "DEL"), srcs=("EDM", "Website"))


@pytest.fixture(params=[True, False], ids=["fast", "compatible"])
def mode(request, monkeypatch):
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", request.param)


@pytest.mark.parametrize("clean", ["auto", "1", "0"])
def test_same_report_as_the_old_format(tmp_path, mode, clean):
    """同一批問卷，新舊格式產生的報表相同；清理模式、浮水印不影響。"""
    kit.run_engine(write_export(tmp_path / "old.xlsx", DATA), tmp_path / "a.xlsx", EVA_CLEAN="0")
    log = kit.run_engine(write_new_export(tmp_path / "new.xlsx", DATA), tmp_path / "b.xlsx", EVA_CLEAN=clean)
    assert "新版匯出格式" in log and "⚠" not in log
    assert kit.diff(kit.snapshot(tmp_path / "a.xlsx"), kit.snapshot(tmp_path / "b.xlsx")) == []


def test_update_and_mixing_with_old_files(tmp_path):
    a, b = random_surveys(1, 30, 1), random_surveys(50, 30, 2, months=(12,))
    old, new = write_export(tmp_path / "old.xlsx", a), write_new_export(tmp_path / "new.xlsx", b)
    kit.run_engine([old, new], tmp_path / "full.xlsx", EVA_CLEAN="auto")
    kit.run_engine(old, tmp_path / "upd.xlsx")
    for skipped in (0, 150):                                  # 再次匯入同一檔案 → 全部略過
        log = kit.run_engine(new, tmp_path / "upd.xlsx", "DATA_ONLY", EVA_CLEAN="auto")
        assert f"略過已存在問卷 {skipped} 列" in log
    for sheet in ("滿意度明細", "原因明細"):
        x, y = (list(openpyxl.load_workbook(tmp_path / f)[sheet].values) for f in ("full.xlsx", "upd.xlsx"))
        assert x == y


PASSENGER = ("問卷編號 性別 會員卡號 會員卡別 國籍 搭機年度 搭機月份 搭機日期 班機編號 機型 艙等 座位號碼 起飛城市 抵達城市 "
             "關聯航段DEP 關聯航段ARR 中文姓名 英文姓名 年齡 填答來源 填寫日期").split()


def test_cleaned_copy_has_the_layout_used_before(tmp_path):
    """另存的清理檔：頁籤、欄位、順序與數字/文字的寫法都與舊版清理檔(如 NOV2026)相同，且可再匯入。"""
    src = write_new_export(tmp_path / "new.xlsx", DATA)
    out = tmp_path / "o.xlsx"
    kit.run_engine(src, out, EVA_CLEAN="auto", EVA_CLEAN_SAVE="1", EVA_CLEAN_SAVE_DIR=str(tmp_path / "raw"))
    saved, = (tmp_path / "raw").iterdir()
    wb = openpyxl.load_workbook(saved)
    assert wb.sheetnames == [kit.SAT_SHEET, kit.RSN_SHEET]
    sat, rsn = (list(ws.values) for ws in wb)
    assert list(sat[0]) == PASSENGER + ["題號", "題目", "分數"]
    assert list(rsn[0]) == PASSENGER + ["題號", "關聯滿意度題目", "關聯滿意度分數", "題目", "選項", "細項1題號", "細項1題目", "細項1選項",
                                        "細項2題號", "細項2題目", "細項2選項"]
    a, b = dict(zip(sat[0], sat[1])), dict(zip(rsn[0], rsn[1]))
    for row in (a, b):
        assert [type(row[c]) for c in ("問卷編號", "會員卡號", "搭機年度", "搭機月份", "搭機日期", "題號")] == [int] * 6
        assert row["關聯航段DEP"] == row["起飛城市"] and row["關聯航段ARR"] == row["抵達城市"] and row["搭機日期"] == 1
    assert type(a["分數"]) is str and type(b["關聯滿意度分數"]) is int
    again = tmp_path / "again.xlsx"
    kit.run_engine(saved, again, EVA_CLEAN="auto")
    assert kit.diff(kit.snapshot(out), kit.snapshot(again)) == []


def test_report_has_no_personal_data(tmp_path):
    src = write_new_export(tmp_path / "new.xlsx", DATA)
    out = tmp_path / "o.xlsx"
    kit.run_engine(src, out, EVA_CLEAN="auto")
    with zipfile.ZipFile(out) as z:
        content = b"".join(z.read(n) for n in z.namelist())
    assert not any(w.encode() in content for w in ("王小明", "WANG HSIAOMING", "3300000001"))


def test_file_without_scores_is_refused(tmp_path):
    src = write_new_export(tmp_path / "new.xlsx", [survey(1, scores={}, reasons={})])
    old = tmp_path / "o.xlsx"
    old.write_bytes(b"keep")
    with pytest.raises(RuntimeError, match="沒有任何評分"):
        kit.run_engine(src, old, EVA_CLEAN="auto")
    assert old.read_bytes() == b"keep"


def test_surveys_missing_from_the_basics_are_reported(build, tmp_path):
    data = [survey(i, scores={14: 1}) for i in (1, 2, 3)]
    log = kit.run_engine(write_new_export(tmp_path / "n.xlsx", data, basics=data[:2]), tmp_path / "o.xlsx", EVA_CLEAN="auto")
    assert "評分 1 列、原因 1 列" in log
    assert openpyxl.load_workbook(tmp_path / "o.xlsx")["滿意度明細"].max_row == 3


def test_changed_headers_give_a_clear_message(tmp_path):
    src = write_new_export(tmp_path / "n.xlsx", [survey(1, scores={14: 1})])
    wb = openpyxl.load_workbook(src)
    wb["基本資料頁籤"]["M3"] = "出發地"
    wb.save(src)
    with pytest.raises(RuntimeError, match="缺少欄位：起飛城市"):
        kit.run_engine(src, tmp_path / "o.xlsx", EVA_CLEAN="auto")


def test_format_in_2027(tmp_path):
    """2027 年改版後的新格式：接在 2026 年舊格式報表之後更新，等同兩檔一次重建；年度與目標值沿用。"""
    a, b = random_surveys(1, 40, 1, months=(12,)), random_surveys(100, 40, 2, years=(2027,), months=(1,))
    old, new = write_export(tmp_path / "old.xlsx", a), write_new_export(tmp_path / "new.xlsx", b)
    kit.run_engine([old, new], tmp_path / "full.xlsx", EVA_CLEAN="auto")
    kit.run_engine(old, tmp_path / "upd.xlsx", EVA_CLEAN="auto")
    log = kit.run_engine(new, tmp_path / "upd.xlsx", "DATA_ONLY", EVA_CLEAN="auto")
    assert "新增明細：滿意度 200 列" in log and "2027 年 1 月" in log
    full, upd = (openpyxl.load_workbook(tmp_path / f) for f in ("full.xlsx", "upd.xlsx"))
    for sheet in ("滿意度明細", "原因明細"):
        assert list(full[sheet].values) == list(upd[sheet].values)
    rows = {str(r[1].value): [c.value for c in r[2:9]] for r in full["年度目標達成"].iter_rows(min_row=18)}
    assert rows["2027"] == rows["2026"] == [4.49, 4.49, 4.29, 4.29, 4.41, 4.49, 4.29]


def test_subitems_are_kept_when_the_new_export_has_them(tmp_path):
    src = write_new_export(tmp_path / "n.xlsx", [survey(1, scores={16: 1}, reasons={16: [("Food & Beverage Staff", None)]})])
    wb = openpyxl.load_workbook(src)
    ws = wb[kit.RSN_SHEET]
    for col, (title, value) in enumerate((("細項1題號", "16"), ("細項1題目", "What aspect ..."), ("細項1選項", "Speed")), ws.max_column + 1):
        ws.cell(3, col).value, ws.cell(4, col).value = title, value
    wb.save(src)
    kit.run_engine(src, tmp_path / "o.xlsx", EVA_CLEAN="auto")
    head, row = openpyxl.load_workbook(tmp_path / "o.xlsx")["原因明細"].values
    row = dict(zip(head, row))
    assert (row["原因選項"], row["細項"], row["待改善原因"]) == ("Food & Beverage Staff", "Speed", "Speed")


def test_old_format_never_takes_the_new_route(tmp_path):
    """舊格式照原有流程清理，即使活頁簿另有「基本資料」頁籤。"""
    src = write_export(tmp_path / "old.xlsx", DATA, preface=["CONFIDENTIAL", ""])
    kit.run_engine(src, tmp_path / "a.xlsx", EVA_CLEAN="auto")
    wb = openpyxl.load_workbook(src)
    wb.create_sheet("基本資料頁籤").append(["其他內容"])
    wb.save(src)
    log = kit.run_engine(src, tmp_path / "b.xlsx", EVA_CLEAN="auto")
    assert "新版匯出格式" not in log and "需要清理" in log
    assert kit.diff(kit.snapshot(tmp_path / "a.xlsx"), kit.snapshot(tmp_path / "b.xlsx")) == []
