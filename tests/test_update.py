# -*- coding: utf-8 -*-
"""DATA_ONLY(僅更新資料與標題)與舊版檔案升級。
核心不變條件：逐月 DATA_ONLY 累積的結果，其下拉、具名清單、清單與標題必須等同一次 FULL 建立。"""
import openpyxl
import pytest

import evakit as kit
from evakit import random_surveys, survey
from test_engine import LONG, check_reason_columns

M1 = random_surveys(1, 90, 5, months=(4, 5), cards=("NIL", "CE", "CD", "CG"))
M2 = random_surveys(91, 40, 6, months=(11,), cards=("NIL", "CE", "CD", "CG"))
M2_NEW = random_surveys(91, 40, 6, months=(11,), cities=("AMS", "SEA", "ZZZ", "TPE"), aircraft=("321", "781"),
                        cards=("CE", "GC", "NIL"))
M3_NEW = random_surveys(131, 40, 7, years=(2027,), months=(1,), cities=("CTU", "BKK", "KTI"), cards=("CD", "AA"),
                        cabins="C")


def structure(path, ignore=()):
    """清單 L 欄(原始月份)未被任何公式或下拉引用，且兩種模式的型別不同(數值/文字)，統一為文字再比。"""
    s = kit.structure(path)
    s["清單頁"] = {k: v for k, v in s["清單頁"].items() if k not in ignore}
    s["清單頁"]["L"] = [str(v) for v in s["清單頁"]["L"]]
    return s


def month_type_free(snap):
    for ref, cell in snap["清單"]["儲存格"].items():
        if ref[0] == "L" and ref[1:].isdigit() and ref != "L1":
            snap["清單"]["儲存格"][ref] = ("-", str(cell[1])) + cell[2:]
    return snap


# ============================ 逐月更新 = 一次建立 ============================
@pytest.mark.parametrize("later", [[M2], [M2_NEW], [M2_NEW, M3_NEW]], ids=["same-categories", "new-cities", "three-months"])
def test_monthly_updates_equal_one_full_build(build, later):
    """v2.6 標題、v2.7 月份與連動清單、v3.3 卡別順序：更新後不得過期或錯位。"""
    full = build(M1, *later, out="full.xlsx")
    upd = build(M1, out="upd.xlsx")
    for m in later:
        upd = build(m, out="upd.xlsx", mode="DATA_ONLY")
    assert kit.diff(structure(full), structure(upd)) == []
    assert kit.package_problems(upd) == []


def test_update_without_new_categories_equals_full_build_entirely(build):
    """沒有新分類時，整本活頁簿(公式、樣式、欄寬、圖片…)都要相同。"""
    full = month_type_free(kit.snapshot(build(M1, M2, out="full.xlsx")))
    build(M1, out="upd.xlsx")
    upd = month_type_free(kit.snapshot(build(M2, out="upd.xlsx", mode="DATA_ONLY")))
    assert kit.diff(full, upd) == []


def test_update_order_does_not_matter(build):
    build(M1, out="a.xlsx")
    a = build(M2, out="a.xlsx", mode="DATA_ONLY")
    build(M2, out="b.xlsx")
    b = build(M1, out="b.xlsx", mode="DATA_ONLY")
    assert kit.diff(structure(a), structure(b)) == []


def test_repeating_an_update_changes_nothing(build):
    build(M1)
    before = kit.snapshot(build(M2, mode="DATA_ONLY"))
    after = kit.snapshot(build(M1, M2, mode="DATA_ONLY"))
    assert kit.diff(before, after) == []
    assert "新增明細：滿意度 0 列、原因 0 列" in build.log


def test_update_keeps_manual_work(build):
    out = build(M1)
    wb = openpyxl.load_workbook(out)
    wb["年度目標達成"]["C22"] = 4.11
    wb["互動查詢"]["A3"] = "自訂標題　資料期間：2026 年 4 月 ～ 2026 年 5 月（共 2 個月別） (APR 2026 – MAY 2026) 自訂結尾"
    wb["城市排行"]["N30"] = "人工備註"
    wb["互動查詢"]["D10"], wb["互動查詢"]["C8"] = "TPE", 5
    wb["原因解析"].column_dimensions["C"].width = 150
    wb.save(out)
    wb = openpyxl.load_workbook(build(M2, mode="DATA_ONLY"))
    assert wb["年度目標達成"]["C22"].value == 4.11 and wb["城市排行"]["N30"].value == "人工備註"
    assert wb["互動查詢"]["D10"].value == "TPE" and (wb["互動查詢"]["C8"].value, wb["互動查詢"]["D8"].value) == (5, 5)
    assert wb["原因解析"].column_dimensions["C"].width == 150
    assert wb["互動查詢"]["A3"].value == ("自訂標題　資料期間：2026 年 4 月 ～ 2026 年 11 月（共 3 個月別） "
                                       "(APR 2026 – NOV 2026) 自訂結尾")


def test_edited_title_is_kept_and_reported(build):
    """v2.6：標題已找不到期間文字時保留原文，並於處理記錄提示。"""
    out = build(M1)
    wb = openpyxl.load_workbook(out)
    wb["問卷項目總覽"]["B2"] = "自訂標題"
    wb.save(out)
    wb = openpyxl.load_workbook(build(M2, mode="DATA_ONLY"))
    assert wb["問卷項目總覽"]["B2"].value == "自訂標題" and "2026年11月" in wb["年度目標達成"]["B2"].value
    assert [line for line in build.log.splitlines() if "⚠" in line and "B2" in line and "問卷項目總覽" in line]


def test_update_warns_when_a_full_build_is_needed(build):
    """v2.6/v2.7/v2.9：分析表的列固定，新分類須提示重建。"""
    build(M1)
    assert not build(M2, mode="DATA_ONLY") or "⚠" not in build.log
    new = [survey(900, 2028, 1, "ZZZ", "AA", aircraft="999", scores={14: 1}, reasons={14: [("全新原因", None)]})]
    build(new, mode="DATA_ONLY")
    for text in ("出現新的待改善原因", "新的起飛城市：ZZZ", "新的機型：999", "新的會員卡別：AA", "未列出 2028 年"):
        assert text in build.log, text


def test_update_of_file_saved_by_excel(build):
    """v2.10：Excel 會把相鄰同寬的欄併成一筆；直接調整其中一欄會寫出重疊範圍而使檔案毀損。"""
    out = build(M1)
    wb = openpyxl.load_workbook(out)
    for ws in wb.worksheets[:7]:
        for col in "BCDEFGHIJKL":
            ws.column_dimensions[col].width = 10
    wb.save(out)
    kit.group_columns(out)
    more = [survey(500 + i, scores={14: 1}, reasons={14: [(t, None)]}) for i, t in enumerate(LONG)]
    build(more, mode="DATA_ONLY")
    assert kit.package_problems(out) == []
    wb = openpyxl.load_workbook(out)
    assert wb["原因解析"].column_dimensions["C"].width >= 90 and wb["原因解析"].column_dimensions["D"].width == 10


# ============================ 舊版檔案升級 ============================
OLD = {"v2.1": "c7a5005", "v2.2": "3cae529", "v2.3": "502d1b6", "v2.4": "2633fae", "v2.5": "051ca0d", "v2.6": "817fc07",
       "v2.7": "0ec9a86", "v2.8": "3b76409", "v2.9": "0a48761", "v2.10": "78b3fd7", "v2.11": "274c46f", "v3.2": "533ad8e"}
every_version = pytest.mark.parametrize("rev", OLD.values(), ids=OLD.keys())


@every_version
@pytest.mark.parametrize("later", [M2, M2_NEW], ids=["same", "new"])
def test_old_file_upgrades_to_current_structure(build, old_engine, rev, later):
    """舊版建立、再由 Excel 存檔過的檔案，以目前版本更新後應與目前版本 FULL 的結構一致。"""
    old = old_engine(rev)
    full = build(M1, later, out="full.xlsx")
    out = build(M1, engine=old)
    kit.group_columns(out)
    build(later, mode="DATA_ONLY")
    assert kit.package_problems(out) == []
    # AC~AF 第 4 列為舊版單格月份的條件轉換，已無公式引用
    a, b = (structure(f, ignore=("AC", "AD", "AE", "AF")) for f in (full, out))
    a["資料概況"].pop("涵蓋服務項目")
    b["資料概況"].pop("涵蓋服務項目", b["資料概況"].pop("涵蓋服務構面", None))
    assert kit.diff(a, b) == []
    wb = openpyxl.load_workbook(out)
    assert "分析圖表" not in wb.sheetnames                                             # v2.2
    assert {n: len(wb[n]._images) for n in kit.ANALYSIS_SHEETS} == {
        **dict.fromkeys(kit.ANALYSIS_SHEETS, 1), "交叉分析": 4}                         # v2.8
    assert wb["互動查詢"]["H10"].value == "達標狀態"
    assert [c.value for c in wb["交叉分析"]["B"][3:7]] == ["CD", "CG", "CE", "NIL"]           # v3.3


@pytest.mark.parametrize("rev", ["2633fae", "817fc07", "78b3fd7", "533ad8e"], ids=["v2.4", "v2.6", "v2.10", "v3.2"])
def test_upgraded_analysis_pages_equal_current_full_build(build, old_engine, rev):
    """v2.4 起版面列位相同：升級後各分析頁(公式、樣式、欄寬…)與目前版本 FULL 完全一致。"""
    old = old_engine(rev)
    a = kit.snapshot(build(M1, M2, out="full.xlsx"))
    build(M1, engine=old)
    b = kit.snapshot(build(M2, mode="DATA_ONLY"))
    for page in kit.ANALYSIS_SHEETS[1:] + ["目標參照", "滿意度明細", "原因明細"]:
        for s in (a, b):                                      # 互斥的條件式格式先後不影響結果
            s[page]["條件式格式"] = sorted(s[page]["條件式格式"], key=repr)
        assert kit.diff(a[page], b[page]) == [], page


@pytest.mark.parametrize("choice, want", [
    ("Q1（1-3月）", (1, 3)), ("Q2（4-6月）", (4, 6)), ("Q3（7-9月）", (7, 9)), ("Q4（10-12月）", (10, 12)),
    ("上半年（1-6月）", (1, 6)), ("下半年（7-12月）", (7, 12)), (5, (5, 5)), ("全部", (4, 11))])
def test_old_month_choice_is_converted(build, old_engine, choice, want):
    """v2.11：舊檔單格月份改為起月～迄月，並保留原本選擇的期間；選「全部」者為已匯入的月份。"""
    out = build(M1, engine=old_engine("78b3fd7"))
    wb = openpyxl.load_workbook(out)
    wb["互動查詢"]["D8"] = choice
    wb["原因解析"]["H6"] = choice
    wb.save(out)
    wb = openpyxl.load_workbook(build(M2, mode="DATA_ONLY"))
    assert (wb["互動查詢"]["C8"].value, wb["互動查詢"]["D8"].value) == want
    assert (wb["原因解析"]["H6"].value, wb["原因解析"]["I6"].value) == want


def test_old_wrapped_reason_rows_are_reset(build, old_engine):
    """v2.9：舊檔因換行撐高的列高一併清除，長原因單行完整顯示。"""
    month = [survey(i, scores={14: 1}, reasons={14: [(t, None)]}) for i, t in enumerate(LONG, 1)]
    out = build(month, engine=old_engine("3b76409"))
    wb = openpyxl.load_workbook(out)
    for r in range(6, 9):
        wb["原因解析"].row_dimensions[r].height = 45
    wb.save(out)
    build([survey(50, month=6, scores={14: 1}, reasons={14: [(LONG[2], None)]})], mode="DATA_ONLY")
    check_reason_columns(openpyxl.load_workbook(out), LONG)
