# -*- coding: utf-8 -*-
"""FULL 模式的回歸測試：讀取/清理規則、目標值、清單、版面。每項註明當初修正的版本。"""
import json
import re

import openpyxl
import pytest

import evakit as kit
from evakit import FACE_ORDER, random_surveys, survey

LOW = {14: 2, 16: 5, 17: 5, 18: 5, 26: 5}


def detail(path, sheet="滿意度明細"):
    ws = openpyxl.load_workbook(path)[sheet]
    head, *rows = ws.iter_rows(values_only=True)
    return [dict(zip(head, r)) for r in rows]


def engine():
    return kit.load_module(kit.ENGINE)


# ============================ 資料規則 ============================
def test_ctu_iad_regions_and_unknown_city(build):
    """v2.2：CTU、IAD 原本歸入「其他」。"""
    out = build([survey(i, city=c, scores=LOW) for i, c in enumerate(("CTU", "IAD", "TPE", "ZZZ"), 1)])
    got = {r["起飛城市"]: r["區域"] for r in detail(out)}
    assert got == {"CTU": "中國/香港/澳門", "IAD": "北美", "TPE": "台灣", "ZZZ": "其他"}
    assert "['ZZZ']" in build.log


def test_documented_airports_match_region_mapping(build):
    """「使用說明」列出的機場代碼必須與實際歸併結果一致。"""
    out = build([survey(1, scores=LOW)])
    ws = openpyxl.load_workbook(out)["使用說明"]
    text = next(c.offset(0, 1).value for c in ws["B"] if c.value == "區域(依起飛城市)")
    doc = {code: name for name, body in re.findall(r"([^；=]+)=([^；]+)", text) for code in re.findall(r"\b[A-Z]{3}\b", body)}
    assert len(doc) > 25
    out = build([survey(i, city=c, scores=LOW) for i, c in enumerate(doc, 1)])
    assert {r["起飛城市"]: r["區域"] for r in detail(out)} == doc


def test_2025_counts_only_edm(build):
    out = build([survey(1, 2025, src="Website", scores=LOW), survey(2, 2025, src="EMD連結", scores=LOW),
                 survey(3, 2026, src="Website", scores=LOW)])
    assert {r["問卷編號"] for r in detail(out)} == {2, 3} == {r["問卷編號"] for r in detail(out, "原因明細")}


def test_messy_source_values(build):
    """年度為小數、分數為文字、機型為數字、細項空白等來源差異。"""
    # 年月空白會使 pandas 把整欄讀成小數(2026.0)；分數夾雜文字會使整欄成為文字
    blank = survey(9, None, None, scores={14: "未填"})
    a = survey(1, 2026, 5, aircraft=321, scores={14: "2", 16: "5"}, reasons={14: [("選項甲", " ")]})
    b = survey(2, 2026, 5, scores={14: 3}, reasons={14: [("選項甲", "細項乙"), ("選項甲", "細項乙")]})
    out = build([a, a, b, blank])
    rows = [r for r in detail(out) if r["問卷編號"] != 9]
    assert len(rows) == 3, "同一問卷同一項目只計一次"
    assert [(r["搭機年度"], r["搭機月份"], r["機型"], r["分數"]) for r in rows][:2] == [("2026", 5, "321", 2), ("2026", 5, "321", 5)]
    assert [type(r["分數"]) for r in rows] == [int] * 3
    assert [r["待改善原因"] for r in detail(out, "原因明細")] == ["選項甲", "細項乙"]


def test_same_survey_number_in_another_city_or_month_is_kept(build):
    """去除重複以「問卷編號×項目×年×月×城市」為準，不得只看問卷編號。"""
    out = build([survey(1, city="TPE", scores=LOW), survey(1, city="NRT", scores=LOW), survey(1, month=6, city="TPE", scores=LOW)])
    assert len(detail(out)) == 15


def test_clean_mode_finds_header_and_keeps_only_survey_items(build):
    s = [survey(i, scores={**LOW, 99: 1}, reasons={14: [("原因1", None)]}) for i in range(1, 8)]
    out = build(s, write=dict(preface=("EVA CONFIDENTIAL", ""), extra_blank_col=True), EVA_CLEAN="auto")
    assert "需要清理" in build.log
    assert {r["構面"] for r in detail(out)} == set(FACE_ORDER)
    plain = build([survey(i, scores=LOW) for i in range(1, 8)], out="b.xlsx", EVA_CLEAN="auto")
    assert "直接讀取產製，不清理" in build.log
    assert kit.diff(kit.snapshot(out), kit.snapshot(plain)) == []


# ============================ 目標值 ============================
def targets(path):
    ws = openpyxl.load_workbook(path)["年度目標達成"]
    start = next(c.row for c in ws["B"] if str(c.value).startswith("三、目標值"))
    return {ws.cell(r, 2).value: [ws.cell(r, c).value for c in range(3, 10)] for r in range(start + 2, start + 7)
            if ws.cell(r, 2).value}


def test_targets_blank_stays_blank_and_years_are_independent(build):
    """v2.2 留空不得變成 0；v2.5 只調整所選年度，新年度沿用前一年度。"""
    vals = [4.6, None, 4.3, 4.3, 4.5, None, 4.2]
    out = build([survey(1, scores=LOW), survey(2, 2028, scores=LOW)], EVA_TARGETS=json.dumps({"2027": vals}))
    base = engine().YEAR_TARGETS
    assert targets(out) == {"2024": base["2024"], "2025": base["2025"], "2026": base["2026"], "2027": vals, "2028": vals}


def test_default_lounge_targets_2026():
    """v2.2：貴賓室三項目標值改為 4.29。"""
    mod = engine()
    got = dict(zip([n for n, _ in mod.YEAR_ITEMS], mod.YEAR_TARGETS["2026"]))
    assert [got[k] for k in ("貴賓室人員服務", "貴賓室環境", "貴賓室服務")] == [4.29] * 3


@pytest.mark.parametrize("raw", ['{"2026":[1,2]}', '{"26":[4,4,4,4,4,4,4]}', '{"2026":[4,4,4,4,4,4,9]}', "[1]", "{",
                                 '{"2026":[4,4,4,4,4,4,"x"]}'])
def test_bad_targets_are_rejected_not_ignored(build, raw):
    with pytest.raises(ValueError, match="EVA_TARGETS"):
        build([survey(1, scores=LOW)], EVA_TARGETS=raw)


def test_all_years_uses_latest_data_year_target(build):
    """v2.3：年度選「全部」時不得採用預留的空白年度(2027)，應為資料中最新年度。"""
    out = build([survey(1, 2025, scores=LOW), survey(2, 2026, scores=LOW)],
                EVA_TARGETS=json.dumps({"2027": [None] * 7}))
    wb = openpyxl.load_workbook(out)
    for ref in ("B12", "G2", "G3", "G4"):
        row = int(re.search(r",(\d+)\)$", wb["目標參照"][ref].value)[1])
        assert wb["年度目標達成"].cell(row, 2).value == "2026"


# ============================ 清單與標題 ============================
def test_card_order_everywhere(build):
    """v3.3：會員卡別一律依 CD、CG、CE、GC、NIL，其他接在後面。"""
    cards = ["CD", "CG", "CE", "GC", "NIL", "AA"]
    out = build([survey(i, card=c, scores=LOW) for i, c in enumerate(reversed(cards), 1)])
    s = kit.structure(out)
    assert s["清單頁"]["B"] == ["會員卡別", "全部"] + cards
    assert s["具名清單"]["卡_0"] == s["具名清單"]["卡_1"] == ["全部"] + cards
    ws = openpyxl.load_workbook(out)["交叉分析"]
    top = next(c.row for c in ws["B"] if str(c.value).startswith("會員卡別 ×"))
    assert [ws.cell(top + 2 + i, 2).value for i in range(6)] == cards


def test_month_filters_start_as_whole_year_with_numeric_months(build):
    """v2.7/v2.11：預設 1~12 月且為數值，否則與明細的數值月份比對不到。"""
    out = build(random_surveys(1, 20, months=(2, 11)))
    wb = openpyxl.load_workbook(out)
    cells = {"互動查詢": "C8 D8", "問卷項目總覽": "K5 L5", "交叉分析": "J5 K5", "城市排行": "L5 M5", "原因解析": "H6 I6"}
    for page, refs in cells.items():
        a, b = refs.split()
        assert (wb[page][a].value, wb[page][b].value) == (1, 12), page
        used = {c for d in wb[page].data_validations.dataValidation for c in str(d.sqref).split() if "$M$" in d.formula1}
        assert used == {a, b}, page


def test_titles_show_period(build):
    """單月、跨月兩種標題；年度空白的列不影響期間(v2.6)。"""
    t = kit.structure(build([survey(1, 2026, 5, scores=LOW)]))["標題"]
    assert t["使用說明!B4"].startswith("資料期間：2026 年 5 月　│") and "(MAY 2026)" in t["互動查詢!A3"]
    t = kit.structure(build([survey(1, 2025, 12, scores=LOW), survey(2, 2026, 2, scores=LOW),
                             survey(3, None, None, scores=LOW)]))["標題"]
    assert "2025 年 12 月 ～ 2026 年 2 月（共 2 個月別） (DEC 2025 – FEB 2026)" in t["互動查詢!A3"]
    assert t["年度目標達成!B2"].endswith("(2025年12月～2026年2月)") and t["問卷項目總覽!B2"].endswith("(2025年12月～2026年2月)")


# ============================ 版面 ============================
LONG = ["Cleanliness and upkeep of the environment (tables, chairs, floors, restrooms, and shower room)",
        "貴賓室環境整潔與維護（桌椅、地板、洗手間及淋浴間）", "短"]


def units(text):
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in str(text))


def width(ws, *cols):
    return sum(ws.column_dimensions[c].width for c in cols)


def check_reason_columns(wb, reasons):
    need = max(map(units, reasons))
    for sheet, cols, rows in (("原因解析", "C", range(6, 6 + len(reasons))), ("問卷項目總覽", "H", range(5, 10)),
                              ("互動查詢", "GHIJ", range(19, 29))):
        ws = wb[sheet]
        assert width(ws, *cols) >= need, sheet
        for r in rows:
            assert not ws[f"{cols[0]}{r}"].alignment.wrap_text, (sheet, r)
            assert ws.row_dimensions[r].height is None, (sheet, r)
    for sheet in ("滿意度明細", "原因明細"):
        ws = wb[sheet]
        for col in ws.iter_cols():
            assert width(ws, col[0].column_letter) >= max(units(c.value) for c in col if c.value is not None), (sheet, col[0].value)


def test_reason_text_fits_on_one_line(build):
    """v2.9/v2.10：待改善原因與明細各欄完整顯示、不換行。"""
    out = build([survey(i, scores={14: 1}, reasons={14: [(t, None)]}) for i, t in enumerate(LONG, 1)])
    check_reason_columns(openpyxl.load_workbook(out), LONG)


def test_title_logo_on_every_page(build):
    """v2.8：各分頁標題列有尾翼標誌，交叉分析四個表各一個。"""
    wb = openpyxl.load_workbook(build(random_surveys(1, 20)))
    assert {n: len(wb[n]._images) for n in kit.ANALYSIS_SHEETS} == {**dict.fromkeys(kit.ANALYSIS_SHEETS, 1), "交叉分析": 4}
    assert "分析圖表" not in wb.sheetnames and wb.active.title == "互動查詢"
    assert [s.title for s in wb if s.sheet_state != "visible"] == ["清單", "目標參照"]


def test_wording_and_explanation_rows(build):
    """v2.3：分析頁一律稱「項目」，不再出現「構面」；v2.10：合併儲存格的長說明列高足夠，不被截斷。"""
    wb = openpyxl.load_workbook(build([survey(1, scores=LOW)]))
    assert not [(n, c.coordinate) for n in kit.ANALYSIS_SHEETS for row in wb[n].iter_rows() for c in row
                if isinstance(c.value, str) and not c.value.startswith("=") and "構面" in c.value]
    ws, checked = wb["使用說明"], 0
    for m in ws.merged_cells.ranges:
        text = str(ws.cell(m.min_row, m.min_col).value or "")
        if m.coord.startswith("C") and units(text) > width(ws, "C", "D"):
            assert (ws.row_dimensions[m.min_row].height or 15) >= 15 * units(text) / width(ws, "C", "D"), text
            checked += 1
    assert checked


def test_filter_and_freeze_cover_all_rows(build):
    out = build(random_surveys(1, 40, cities=("TPE", "NRT", "BKK", "ZZZ")))
    wb = openpyxl.load_workbook(out)
    n = len({r["起飛城市"] for r in detail(out)})
    assert (wb["城市排行"].auto_filter.ref, wb["城市排行"].freeze_panes) == (f"B4:I{4 + n}", "B5")
    for name in ("滿意度明細", "原因明細"):
        assert (wb[name].auto_filter.ref, wb[name].freeze_panes) == (wb[name].dimensions, "A2")


def test_output_opens_without_repair(build):
    assert kit.package_problems(build(random_surveys(1, 60, months=(1, 2, 3), cities=("TPE", "ZZZ", "CTU")))) == []


def test_command_line_run_uses_env_vars(tmp_path):
    """以獨立程序直接執行引擎檔(每月作業的命令列用法)。"""
    import os
    import subprocess
    import sys
    src, out = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 10)), tmp_path / "out.xlsx"
    env = {**{k: v for k, v in os.environ.items() if not k.startswith("EVA_")}, "EVA_INPUT_FILES": src,
           "EVA_OUTPUT_FILE": str(out), "EVA_CLEAN_SAVE": "0", "PYTHONIOENCODING": "utf-8", "PYTHONDONTWRITEBYTECODE": "1"}
    for mode in ("FULL", "DATA_ONLY"):
        r = subprocess.run([sys.executable, str(kit.ENGINE)], env={**env, "EVA_UPDATE_MODE": mode}, capture_output=True)
        assert r.returncode == 0, r.stderr.decode(errors="replace")
    same = tmp_path / "same.xlsx"
    kit.run_engine(src, same)
    kit.run_engine(src, same, "DATA_ONLY")
    assert kit.diff(kit.snapshot(out), kit.snapshot(same)) == []
