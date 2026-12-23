# -*- coding: utf-8 -*-
"""v3.5：月份下拉對尚未匯入的月份加註「（尚未匯入）」，更新後自動取消。"""
import openpyxl
import pytest

import evakit as kit
from evakit import Case, random_surveys, survey

NOTE = "（尚未匯入）"
INPUTS = {"互動查詢": ("C8", "D8", "D7"), "問卷項目總覽": ("K5", "L5", "K4"), "交叉分析": ("J5", "K5", "J4"),
          "城市排行": ("L5", "M5", "L4"), "原因解析": ("H6", "I6", "H5")}


def labels(have):
    return [str(m) if m in have else f"{m}{NOTE}" for m in range(1, 13)]


def options(out, recalc, cells=None):
    """各頁起月、迄月下拉實際列出的文字。"""
    wb = openpyxl.load_workbook(out)
    probes = {}
    for page, (a, b, _) in INPUTS.items():
        for ref in (a, b):
            src, = [d.formula1 for d in wb[page].data_validations.dataValidation if ref in str(d.sqref).split()]
            probes.update({(page, ref, k): v for k, v in kit.options_probe(page, src, 13).items()})
    (res, got), = recalc([Case(out, cells or {}, probes)])
    text = lambda v: str(int(v)) if isinstance(v, float) else str(v)
    return res, {(p, r): [text(got[p, r, k]) for k in range(13) if got.get((p, r, k)) not in (None, "")]
                 for p in INPUTS for r in INPUTS[p][:2]}


def test_months_without_data_are_marked_and_cleared_after_update(build, recalc):
    """匯入 1~11 月 → 12 月加註；以「僅更新資料」加入 12 月後取消。"""
    out = build([survey(m, month=m, scores={14: 1}) for m in range(1, 12)])
    assert all(v == labels(range(1, 12)) for v in options(out, recalc)[1].values())
    build([survey(12, month=12, scores={14: 1})], mode="DATA_ONLY")
    assert all(v == labels(range(1, 13)) for v in options(out, recalc)[1].values())


def test_marks_follow_the_year_selected_on_each_page(build, recalc):
    data = [survey(m, 2025, m, scores={14: 1}) for m in range(1, 13)] + [survey(100 + m, 2026, m, scores={14: 1}) for m in (1, 2)]
    cells = {(p, y): year for (p, (_, _, y)), year in zip(INPUTS.items(), ("2026", "2025", "全部", "2026", "2025"))}
    _, got = options(build(data), recalc, cells)
    for (page, _), v in got.items():
        assert v == labels((1, 2) if cells[page, INPUTS[page][2]] == "2026" else range(1, 13)), page


def test_choosing_a_marked_month_works_like_the_number(build, recalc):
    """選了加註的月份：範圍、紅底提醒與迄月選項都照該月計算。"""
    out = build([survey(i, month=1 + i % 3, scores={14: 1}) for i in range(1, 13)])
    base, _ = options(out, recalc, {("互動查詢", "C8"): 2, ("互動查詢", "D8"): 12})
    res, got = options(out, recalc, {("互動查詢", "C8"): f"4{NOTE}", ("互動查詢", "D8"): f"12{NOTE}"})
    assert (res["清單"]["Q6"].value, res["清單"]["Z6"].value) == (4, 12) and res["互動查詢"]["H7"].value == 0
    assert got["互動查詢", "D8"] == labels((1, 2, 3))[3:]
    res, _ = options(out, recalc, {("互動查詢", "C8"): 2, ("互動查詢", "D8"): f"12{NOTE}"})
    assert res["互動查詢"]["H7"].value == base["互動查詢"]["H7"].value == 8


@pytest.mark.parametrize("rev", ["78b3fd7", "c5cb881", "279fed1", "3d55497"])
def test_old_reports_get_the_marks_when_updated(build, old_engine, recalc, rev):
    out = build(random_surveys(1, 30, months=(3, 4)), engine=old_engine(rev))
    build(random_surveys(100, 30, months=(5,)), mode="DATA_ONLY")
    for (page, ref), v in options(out, recalc)[1].items():       # 迄月由起月(3 月)開始列
        assert v == (labels((3, 4, 5)) if ref == INPUTS[page][0] else labels((3, 4, 5))[2:]), (page, ref)
    assert kit.package_problems(out) == []


def test_update_keeps_the_choice_and_drops_an_outdated_mark(build):
    out = build([survey(1, month=11, scores={14: 1})])
    wb = openpyxl.load_workbook(out)
    wb["互動查詢"]["C8"], wb["互動查詢"]["D8"] = 11, f"12{NOTE}"
    wb["原因解析"]["H6"], wb["原因解析"]["I6"] = 10, f"10{NOTE}"
    wb.save(out)
    for no in (2, 3):                                        # 重複更新不可累加下拉或格式規則
        build([survey(no, month=12, scores={14: 1})], mode="DATA_ONLY")
        wb = openpyxl.load_workbook(out)
        assert (wb["互動查詢"]["C8"].value, wb["互動查詢"]["D8"].value) == (11, 12)
        assert (wb["原因解析"]["H6"].value, wb["原因解析"]["I6"].value) == (10, f"10{NOTE}")
        for page, (a, b, _) in INPUTS.items():
            for ref in (a, b):
                assert sum(ref in str(d.sqref).split() for d in wb[page].data_validations.dataValidation) == 1
            assert sum("$Q$" in r.formula[0] for cf in wb[page].conditional_formatting for r in cf.rules if r.formula) == 1


def chosen(out):
    wb = openpyxl.load_workbook(out)
    return {page: (wb[page][a].value, wb[page][b].value) for page, (a, b, _) in INPUTS.items()}


def test_default_range_follows_the_imported_months(build):
    """匯入 1~11 月 → 預設 1~11；更新加入 12 月後自動延伸；自選的範圍保留。"""
    out = build([survey(m, month=m, scores={14: 1}) for m in range(1, 12)])
    assert set(chosen(out).values()) == {(1, 11)}
    wb = openpyxl.load_workbook(out)
    wb["城市排行"]["L5"], wb["城市排行"]["M5"] = 4, 6
    wb.save(out)
    build([survey(12, month=12, scores={14: 1})], mode="DATA_ONLY")
    got = chosen(out)
    assert got.pop("城市排行") == (4, 6) and set(got.values()) == {(1, 12)}


def test_default_range_uses_the_year_selected_on_the_page(build):
    out = build([survey(m, 2025, m, scores={14: 1}) for m in range(1, 13)] + [survey(20, 2026, 1, scores={14: 1})])
    assert set(chosen(out).values()) == {(1, 12)}
    wb = openpyxl.load_workbook(out)
    wb["互動查詢"]["D7"], wb["互動查詢"]["D8"] = "2026", 1
    wb.save(out)
    build([survey(21, 2026, 2, scores={14: 1})], mode="DATA_ONLY")
    got = chosen(out)
    assert got.pop("互動查詢") == (1, 2) and set(got.values()) == {(1, 12)}


@pytest.mark.parametrize("rev", ["c5cb881", "3a8fce1"])
def test_old_whole_year_default_becomes_the_imported_range(build, old_engine, rev):
    out = build([survey(1, month=3, scores={14: 1})], engine=old_engine(rev))
    build([survey(2, month=5, scores={14: 1})], mode="DATA_ONLY")
    assert set(chosen(out).values()) == {(3, 5)}


def test_totals_are_the_same_as_before(build, recalc, old_engine):
    """預設範圍只改變顯示，統計數字與原本的 1~12 月相同。"""
    data = random_surveys(1, 40, months=(2, 5, 9))
    a, b = build(data, out="a.xlsx", engine=old_engine("3a8fce1")), build(data, out="b.xlsx")
    (x, _), (y, _) = recalc([Case(a, {}, {}), Case(b, {}, {})])
    for page in INPUTS:
        skip = set(INPUTS[page][:2])
        cells = [{c.coordinate: c.value for r in wb[page].iter_rows() for c in r if c.coordinate not in skip} for wb in (x, y)]
        assert cells[0] == cells[1], page
