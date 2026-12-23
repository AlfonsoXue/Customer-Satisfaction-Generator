# -*- coding: utf-8 -*-
"""v3.4.1 修正的 13 項資料品質問題：來源檔有空白、NA、題目改字、特殊符號等情況時，統計仍須正確。"""
import openpyxl
import pandas
import pytest

import evakit as kit
from evakit import Case, survey


def overview(path):
    ws = openpyxl.load_workbook(path)["使用說明"]
    return {ws.cell(r, 2).value: ws.cell(r, 3).value for r in range(7, 15)}


# 沒有任何 3 分以下原因時，FULL 以難懂的 TypeError 中止
def test_export_without_any_low_score(build):
    build([survey(1)])


# 起飛城市有空白、又有對照表沒有的新城市時，產製以難懂的 TypeError 中止
def test_blank_city_together_with_unknown_city(build):
    build([survey(1, city=None, scores={14: 1}), survey(2, city="ZZZ", scores={14: 1})])


# 國籍等篩選欄為空白或 NA(納米比亞代碼會被 pandas 視為空值)時，pandas 3 會寫成空白格，「全部」的萬用字元 * 比對不到空白格，該筆評分從所有統計消失(pandas 2 會寫成文字 nan，仍計入).
@pytest.mark.parametrize("nat", [None, "NA"], ids=["blank", "NA"])
def test_row_with_blank_filter_column_is_still_counted(build, recalc, nat):
    out = build([survey(i, scores={14: 3}) for i in range(1, 8)] + [survey(8, nat=nat, scores={14: 3})])
    (wb, _), = recalc([Case(out, {}, {})])
    assert wb["互動查詢"]["H7"].value == 8


# 分數空白的列：互動查詢與年度目標達成把它算進分母，平均被拉低(問卷項目總覽則正確)
def test_blank_score_does_not_lower_the_average(build, recalc):
    out = build([survey(i, scores={14: 4}) for i in range(1, 10)] + [survey(10, scores={14: 3}), survey(11, scores={14: None})])
    (wb, _), = recalc([Case(out, {("互動查詢", "D6"): "報到櫃檯服務"}, {})])
    assert wb["互動查詢"]["F7"].value == pytest.approx(wb["問卷項目總覽"]["C5"].value)


# 問卷項目總覽「最主要待改善原因」：該項目沒有任何低分填答時，仍顯示清單中的第一個原因
def test_no_top_reason_without_low_scores(build, recalc):
    out = build([survey(i, scores={14: 1, 16: 5}) for i in range(1, 8)])
    (wb, _), = recalc([Case(out, {}, {})])
    assert [wb["問卷項目總覽"][f"H{r}"].value for r in (5, 6)] == ["原因1", "—"]


# 各月題目文字不同時，FULL 只認得每個題號的第一種文字，其餘原因被歸為「其他」；逐月 DATA_ONLY 則正確
def test_reworded_question_keeps_its_reasons(build, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, month=4, scores={14: 1})])
    b = kit.write_export(tmp_path / "b.xlsx", [survey(2, month=5, scores={14: 1})], qtext={14: "Check-in service"})
    kit.run_engine([a, b], tmp_path / "o.xlsx")
    faces = [c.value for c in openpyxl.load_workbook(tmp_path / "o.xlsx")["原因明細"]["J"]][1:]
    assert faces == ["報到櫃檯服務"] * 2


# FULL 的「問卷回覆份數」把 2025 年已排除的非 EDM 問卷也算進去，與 DATA_ONLY 及明細不符
def test_survey_count_excludes_rows_dropped_by_edm_rule(build):
    data = [survey(1, 2025, scores={14: 1}), survey(2, 2025, src="Website", scores={14: 1})]
    assert overview(build(data))["問卷回覆份數"] == "1 份"


# 待改善原因含 * ? ~ 或以 > < = 開頭時，COUNTIFS 會把它當成條件而算錯
@pytest.mark.parametrize("a, b", [("*", "x"), ("A~B", "x"), (">a", ">b")],
                         ids=["star", "tilde", "greater"])
def test_reason_text_is_matched_literally(build, recalc, a, b):
    data = [survey(1, scores={14: 1}, reasons={14: [(a, None)]}), survey(2, scores={14: 1}, reasons={14: [(b, None)]})]
    (wb, _), = recalc([Case(build(data), {}, {})])
    assert {wb["原因解析"][f"C{r}"].value: wb["原因解析"][f"D{r}"].value for r in (6, 7)} == {a: 1, b: 1}


# 更新時出現新的艙等，交叉分析沒有該列，也沒有提示須以 FULL 重建(城市、機型、卡別都有提示)
def test_new_cabin_is_warned(build):
    build([survey(1, cabin="Y", scores={14: 1})])
    build([survey(2, cabin="C", scores={14: 1})], mode="DATA_ONLY")
    assert "新的艙等" in build.log


# 機型欄全為數字且某月有空白時，該月被讀成 321.0，與其他月的 321 變成兩個選項
def test_numeric_aircraft_with_blank_cell(build):
    build([survey(1, aircraft=321, scores={14: 1})])
    out = build([survey(2, aircraft=321, scores={14: 1}), survey(3, aircraft=None, scores={14: 1})], mode="DATA_ONLY")
    assert "321.0" not in kit.structure(out)["具名清單"]["型_0"]


# v2.1 舊檔更新後，既有 CTU/IAD 資料列的區域仍為「其他」，與新資料分屬兩區
def test_old_ctu_rows_get_the_new_region(build, old_engine):
    build([survey(1, city="CTU", scores={14: 1})], engine=old_engine("c7a5005"))
    out = build([survey(2, city="CTU", scores={14: 1})], mode="DATA_ONLY")
    assert kit.structure(out)["具名清單"].keys() >= {"城_1"} and "城_2" not in kit.structure(out)["具名清單"]


# 使用者在明細頁加註欄位但沒有緊鄰資料時，更新以難懂的錯誤中止(緊鄰者正常)
def test_note_column_apart_from_the_data(build):
    out = build([survey(1, scores={14: 1})])
    wb = openpyxl.load_workbook(out)
    ws = wb["滿意度明細"]
    ws.cell(1, ws.max_column + 3).value = "我的備註"
    wb.save(out)
    build([survey(2, scores={14: 1})], mode="DATA_ONLY")


# 勾選「一併保留子題（16.1 視為 16）」後，子題列的項目為空白，仍不計入任何分析，只增加「評分紀錄」筆數
def test_kept_subitems_count_as_their_parent_item(build):
    data = [survey(1, scores={14: 1, 16.1: 3}, reasons={14: [("原因1", None)]})]
    out = build(data, EVA_CLEAN="1", EVA_CLEAN_HEADER="1", EVA_CLEAN_SUBITEMS="1")
    assert [c.value for c in openpyxl.load_workbook(out)["滿意度明細"]["L"]][1:] == ["報到櫃檯服務", "貴賓室人員服務"]


# 只差大小寫的原因：COUNTIFS 不分大小寫，分列兩項會各自重複計算
def test_reasons_differing_only_in_case_are_one_item(build, recalc):
    data = [survey(1, scores={14: 1}, reasons={14: [("slow", None)]}), survey(2, scores={14: 1}, reasons={14: [("Slow", None)]})]
    (wb, _), = recalc([Case(build(data), {}, {})])
    ws = wb["原因解析"]
    assert ws["D6"].value == 2 and ws["C7"].value in (None, "", "合計")


# ============================ 相關情境 ============================
def column(path, sheet, name):
    ws = openpyxl.load_workbook(path)[sheet]
    at = [c.value for c in ws[1]].index(name)
    return [r[at].value for r in ws.iter_rows(min_row=2)]


def test_na_is_a_country_only(build):
    """NA 只有在國籍欄是代碼；其他欄仍視為空白。"""
    out = build([survey(1, nat="NA", card="NA", scores={14: 1}, reasons={14: [("原因1", "NA")]})])
    assert (column(out, "滿意度明細", "國籍"), column(out, "滿意度明細", "會員卡別")) == (["NA"], ["未提供"])
    assert column(out, "原因明細", "待改善原因") == ["原因1"]


def test_blank_values_do_not_count_as_a_country_or_city(build):
    ov = overview(build([survey(1, scores={14: 1}), survey(2, nat=None, city=None, flight=None, scores={14: 1})]))
    assert ov["涵蓋旅客國籍"] == "1 國" and ov["涵蓋起飛城市"].startswith("1 個") and ov["涵蓋班機編號"].startswith("1 個")


def test_item_answered_with_its_subitem_counts_once(build):
    data = [survey(1, scores={16.1: 1, 16: 5}, reasons={})]
    out = build(data + [survey(2, scores={16: 2})], EVA_CLEAN="1", EVA_CLEAN_HEADER="1", EVA_CLEAN_SUBITEMS="1")
    assert column(out, "滿意度明細", "分數") == [5, 2]


def test_blank_month_is_reported_and_not_in_the_title(build):
    out = build([survey(1, scores={14: 1}), survey(2, month=None, scores={14: 1})])
    assert "沒有搭機月份" in build.log and overview(out)["資料期間"] == "2026 年 5 月"


def test_first_reasons_after_a_report_without_any(build, recalc):
    build([survey(1)])
    assert overview(build([survey(1)]))["3分以下原因填答"] == "0 筆"
    out = build([survey(2, month=6, scores={14: 1})], mode="DATA_ONLY")
    assert "出現新的待改善原因" in build.log
    recalc([Case(out, {}, {})])


@pytest.mark.parametrize("compatible", [False, True], ids=["fast", "compatible"])
@pytest.mark.slow
def test_old_report_is_repaired_when_updated(build, old_engine, recalc, compatible, monkeypatch):
    """v3.3.1 產生的報表：更新後既有列、公式都改正，且結果與全部重建相同。"""
    first = [survey(i, scores={14: 3}, reasons={14: [("A~B", None)]}) for i in range(1, 7)]
    first += [survey(7, nat=None, aircraft=None, scores={14: 2}, reasons={14: [("*", None)]}),
              survey(8, city=None, card=None, scores={14: 5})]
    first = [dict(s, key={**s["key"], "機型": s["key"]["機型"] and 321}) for s in first]
    second = [survey(20, month=6, nat=None, aircraft=321, scores={14: 1}, reasons={14: [("*", None)]})]
    build(first, engine=old_engine("279fed1"))
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", not compatible)
    upd = build(second, mode="DATA_ONLY")
    assert "已修正既有明細" in build.log and "已更新舊檔的待改善原因統計公式" in build.log
    full = build(first, second, out="full.xlsx")
    for sheet in ("滿意度明細", "原因明細"):
        a, b = (list(openpyxl.load_workbook(p)[sheet].values) for p in (upd, full))
        assert a == b
    (x, _), (y, _) = recalc([Case(upd, {}, {}), Case(full, {}, {})])
    for sheet, cells in {"互動查詢": ("F7", "H7", "G19", "K19", "K20"), "原因解析": ("C6", "D6", "C7", "D7"),
                         "問卷項目總覽": ("C5", "D5", "H5", "H6", "H9")}.items():
        assert [x[sheet][c].value for c in cells] == [y[sheet][c].value for c in cells], sheet
    assert y["互動查詢"]["H7"].value == 9


def test_repaired_cells_keep_their_style(build, old_engine):
    build([survey(1, nat=None, scores={14: 1})], engine=old_engine("279fed1"))
    out = build([survey(2, scores={14: 1})], mode="DATA_ONLY")
    wb = openpyxl.load_workbook(out)
    wb["滿意度明細"]["C2"].value = None
    wb["滿意度明細"]["C2"].fill = openpyxl.styles.PatternFill("solid", fgColor="FFFF00")
    wb.save(out)
    build([survey(3, scores={14: 1})], mode="DATA_ONLY")
    cell = openpyxl.load_workbook(out)["滿意度明細"]["C2"]
    assert cell.value == "未提供" and cell.fill.fgColor.rgb == "00FFFF00"


def test_blank_scores_in_an_old_report_are_reported(build, old_engine):
    build([survey(1, scores={14: 1, 16: None})], engine=old_engine("279fed1"))
    build([survey(2, scores={14: 1})], mode="DATA_ONLY")
    assert "1 列沒有分數" in build.log


def test_city_ranking_shows_the_new_region(build, old_engine):
    build([survey(1, city="CTU", scores={14: 1})], engine=old_engine("c7a5005"))
    out = build([survey(2, city="CTU", scores={14: 1})], mode="DATA_ONLY")
    assert openpyxl.load_workbook(out)["城市排行"]["C5"].value == "中國/香港/澳門"


# ============================ v3.4.1 覆核時找到的情況 ============================
@pytest.mark.parametrize("first_blank", [False, True])
def test_blank_question_texts(tmp_path, first_blank):
    """題目空白的月份：不可中止，題目空白的原因歸「其他」而不是別的項目。"""
    good = kit.write_export(tmp_path / "a.xlsx", [survey(1, month=4, scores={14: 1, 18: 1})])
    bad = kit.write_export(tmp_path / "b.xlsx", [survey(2, scores={14: 1, 18: 1}, reasons={14: [("甲", None)], 18: [("乙", None)]})],
                           qtext={14: None, 18: None})
    kit.run_engine([bad, good] if first_blank else [good, bad], tmp_path / "o.xlsx")
    assert sorted(column(tmp_path / "o.xlsx", "原因明細", "構面")) == sorted(["報到櫃檯服務", "登機服務", "其他", "其他"])


def test_subitem_is_kept_when_the_item_has_no_score(build):
    out = build([survey(1, scores={16: None, 16.1: 1}, reasons={})], EVA_CLEAN="1", EVA_CLEAN_HEADER="1", EVA_CLEAN_SUBITEMS="1")
    assert column(out, "滿意度明細", "分數") == [1]


def test_blank_and_unknown_cabins_are_listed(build):
    out = build([survey(1, cabin="Y", scores={14: 1}), survey(2, cabin="F", scores={14: 1}), survey(3, cabin=None, scores={14: 1}),
                 survey(4, cabin="C", scores={14: 1})])
    want = ["商務艙(C)", "經濟艙(Y)", "F", "未提供"]
    assert kit.structure(out)["具名清單"]["艙_0"] == ["全部", *want]
    rows = [c.value for c in openpyxl.load_workbook(out)["交叉分析"]["B"]]
    at = rows.index("艙等 × 服務項目　平均滿意度分數")
    assert rows[at + 2:at + 6] == want


@pytest.mark.parametrize("compatible", [False, True], ids=["fast", "compatible"])
def test_reason_that_looks_like_a_formula(build, recalc, monkeypatch, compatible):
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", not compatible)
    src = [survey(i, scores={14: 1}, reasons={14: [(v, None)]}) for i, v in enumerate(["=abc", "=1+1", "x", "x"], 1)]
    real = kit.write_export

    def as_text(path, *a, **k):                              # 來源檔中是文字，不是公式
        real(path, *a, **k)
        wb = openpyxl.load_workbook(path)
        for row in wb[kit.RSN_SHEET].iter_rows():
            for c in row:
                if c.data_type == "f":
                    c.data_type = "s"
        wb.save(path)
        return str(path)
    monkeypatch.setattr(kit, "write_export", as_text)
    build(src)
    out = build([dict(s, key={**s["key"], "問卷編號": s["key"]["問卷編號"] + 10}) for s in src], mode="DATA_ONLY")
    (wb, _), = recalc([Case(out, {}, {})])
    page = wb["原因解析"]
    assert {page[f"C{r}"].value: page[f"D{r}"].value for r in (6, 7, 8)} == {"x": 4, "=abc": 2, "=1+1": 2}
    assert wb["問卷項目總覽"]["H5"].value == "x"


@pytest.mark.parametrize("data", [[survey(1, scores={14: None})], [survey(1, 2025, src="Website")], [survey(1, scores={99: 5})]],
                         ids=["blank", "edm", "other"])
def test_nothing_to_count_gives_a_clear_message(build, data):
    with pytest.raises(RuntimeError, match="沒有任何可列入統計的評分"):
        build(data)


def test_other_questions_are_not_counted(build, recalc):
    out = build([survey(i, scores={14: 1, 99: 5}) for i in range(1, 8)])
    (wb, _), = recalc([Case(out, {}, {})])
    assert overview(out)["評分紀錄筆數"] == "7 筆" and wb["城市排行"]["D5"].value == wb["互動查詢"]["H7"].value == 7


def test_new_reason_hidden_by_case_duplicates(build, old_engine):
    def rs(first, *names):
        return [survey(first + i, scores={14: 1}, reasons={14: [(n, None)]}) for i, n in enumerate(names)]
    build(rs(1, "slow", "Slow", "late"), engine=old_engine("b4082c4"))
    build(rs(9, "rude"), mode="DATA_ONLY")
    assert "出現新的待改善原因" in build.log and "只差大小寫" in build.log


def test_warning_looks_at_the_right_table(build):
    build([survey(1, card=None, scores={14: 1})])
    build([survey(2, aircraft=None, scores={14: 1})], mode="DATA_ONLY")
    assert "未列出新的機型：未提供" in build.log and "新的會員卡別" in build.log


def test_old_rows_without_item_are_reported(build, old_engine):
    build([survey(1, scores={14: 1, 16.1: 3}, reasons={14: [("r", None)]})], engine=old_engine("b4082c4"),
          EVA_CLEAN="1", EVA_CLEAN_HEADER="1", EVA_CLEAN_SUBITEMS="1")
    build([survey(2, scores={14: 1})], mode="DATA_ONLY")
    assert "1 列沒有滿意度項目" in build.log


@pytest.mark.parametrize("compatible", [False, True], ids=["fast", "compatible"])
def test_cleared_row_does_not_duplicate_other_surveys(build, monkeypatch, compatible):
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", not compatible)
    data = [survey(i, scores={14: 1}) for i in range(1, 7)]
    out = build(data)
    wb = openpyxl.load_workbook(out)
    for c in wb["滿意度明細"][3]:
        c.value = None
    wb.save(out)
    build(data + [survey(9, scores={14: 1})], mode="DATA_ONLY")
    assert column(out, "滿意度明細", "問卷編號") == [1, None, 3, 4, 5, 6, 2, 9]


@pytest.mark.parametrize("compatible", [False, True], ids=["fast", "compatible"])
def test_inserted_column_does_not_shift_new_rows(build, monkeypatch, compatible):
    monkeypatch.setattr(kit.load_module(kit.ENGINE), "FAST", not compatible)
    out = build([survey(1, scores={14: 1})])
    wb = openpyxl.load_workbook(out)
    wb["滿意度明細"].insert_cols(4)
    wb["滿意度明細"]["D1"] = "我的欄"
    wb.save(out)
    build([survey(2, scores={14: 2})], mode="DATA_ONLY")
    build([survey(3, scores={14: 3})], mode="DATA_ONLY")
    assert "沒有分數" not in build.log
    assert column(out, "滿意度明細", "分數") == [1, 2, 3] and column(out, "滿意度明細", "起飛城市") == ["TPE"] * 3
    assert column(out, "滿意度明細", "我的欄") == [None] * 3


def test_delhi_belongs_to_southeast_asia(build, old_engine):
    """v3.5.2：DEL 歸東南亞；舊報表中歸在「其他」的既有列更新後一併改正。"""
    build([survey(1, city="DEL", scores={14: 1})], engine=old_engine("59a554c"))
    out = build([survey(2, city="DEL", scores={14: 1})], mode="DATA_ONLY")
    for sheet in ("滿意度明細", "原因明細"):
        assert column(out, sheet, "區域") == ["東南亞"] * 2
    assert openpyxl.load_workbook(out)["城市排行"]["C5"].value == "東南亞"
