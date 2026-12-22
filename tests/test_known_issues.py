# -*- coding: utf-8 -*-
"""測試時新發現、尚未修正的錯誤(最小反例)。修正後該項會因 strict 而失敗，屆時移除 xfail 標記即成為回歸測試。"""
import openpyxl
import pandas
import pytest

import evakit as kit
from evakit import Case, survey


def issue(reason, raises=AssertionError, when=True):
    return pytest.mark.xfail(when, strict=True, raises=raises, reason=reason)


def overview(path):
    ws = openpyxl.load_workbook(path)["使用說明"]
    return {ws.cell(r, 2).value: ws.cell(r, 3).value for r in range(7, 15)}


@issue("沒有任何 3 分以下原因時，FULL 以難懂的 TypeError 中止", TypeError)
def test_export_without_any_low_score(build):
    build([survey(1)])


@issue("起飛城市有空白、又有對照表沒有的新城市時，產製以難懂的 TypeError 中止", TypeError)
def test_blank_city_together_with_unknown_city(build):
    build([survey(1, city=None, scores={14: 1}), survey(2, city="ZZZ", scores={14: 1})])


@issue("國籍等篩選欄為空白或 NA(納米比亞代碼會被 pandas 視為空值)時，pandas 3 會寫成空白格，"
       "「全部」的萬用字元 * 比對不到空白格，該筆評分從所有統計消失(pandas 2 會寫成文字 nan，仍計入)", when=int(pandas.__version__.split(".")[0]) >= 3)
@pytest.mark.parametrize("nat", [None, "NA"], ids=["blank", "NA"])
def test_row_with_blank_filter_column_is_still_counted(build, recalc, nat):
    out = build([survey(i, scores={14: 3}) for i in range(1, 8)] + [survey(8, nat=nat, scores={14: 3})])
    (wb, _), = recalc([Case(out, {}, {})])
    assert wb["互動查詢"]["H7"].value == 8


@issue("分數空白的列：互動查詢與年度目標達成把它算進分母，平均被拉低(問卷項目總覽則正確)")
def test_blank_score_does_not_lower_the_average(build, recalc):
    out = build([survey(i, scores={14: 4}) for i in range(1, 10)] + [survey(10, scores={14: 3}), survey(11, scores={14: None})])
    (wb, _), = recalc([Case(out, {("互動查詢", "D6"): "報到櫃檯服務"}, {})])
    assert wb["互動查詢"]["F7"].value == pytest.approx(wb["問卷項目總覽"]["C5"].value)


@issue("問卷項目總覽「最主要待改善原因」：該項目沒有任何低分填答時，仍顯示清單中的第一個原因")
def test_no_top_reason_without_low_scores(build, recalc):
    out = build([survey(i, scores={14: 1, 16: 5}) for i in range(1, 8)])
    (wb, _), = recalc([Case(out, {}, {})])
    assert [wb["問卷項目總覽"][f"H{r}"].value for r in (5, 6)] == ["原因1", "—"]


@issue("各月題目文字不同時，FULL 只認得每個題號的第一種文字，其餘原因被歸為「其他」；逐月 DATA_ONLY 則正確")
def test_reworded_question_keeps_its_reasons(build, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, month=4, scores={14: 1})])
    b = kit.write_export(tmp_path / "b.xlsx", [survey(2, month=5, scores={14: 1})], qtext={14: "Check-in service"})
    kit.run_engine([a, b], tmp_path / "o.xlsx")
    faces = [c.value for c in openpyxl.load_workbook(tmp_path / "o.xlsx")["原因明細"]["J"]][1:]
    assert faces == ["報到櫃檯服務"] * 2


@issue("FULL 的「問卷回覆份數」把 2025 年已排除的非 EDM 問卷也算進去，與 DATA_ONLY 及明細不符")
def test_survey_count_excludes_rows_dropped_by_edm_rule(build):
    data = [survey(1, 2025, scores={14: 1}), survey(2, 2025, src="Website", scores={14: 1})]
    assert overview(build(data))["問卷回覆份數"] == "1 份"


@issue("待改善原因含 * ? ~ 或以 > < = 開頭、或只差大小寫時，COUNTIFS 會把它當成條件而算錯")
@pytest.mark.parametrize("a, b", [("slow", "Slow"), ("*", "x"), ("A~B", "x"), (">a", ">b")],
                         ids=["case", "star", "tilde", "greater"])
def test_reason_text_is_matched_literally(build, recalc, a, b):
    data = [survey(1, scores={14: 1}, reasons={14: [(a, None)]}), survey(2, scores={14: 1}, reasons={14: [(b, None)]})]
    (wb, _), = recalc([Case(build(data), {}, {})])
    assert {wb["原因解析"][f"C{r}"].value: wb["原因解析"][f"D{r}"].value for r in (6, 7)} == {a: 1, b: 1}


@issue("更新時出現新的艙等，交叉分析沒有該列，也沒有提示須以 FULL 重建(城市、機型、卡別都有提示)")
def test_new_cabin_is_warned(build):
    build([survey(1, cabin="Y", scores={14: 1})])
    build([survey(2, cabin="C", scores={14: 1})], mode="DATA_ONLY")
    assert "新的艙等" in build.log


@issue("機型欄全為數字且某月有空白時，該月被讀成 321.0，與其他月的 321 變成兩個選項")
def test_numeric_aircraft_with_blank_cell(build):
    build([survey(1, aircraft=321, scores={14: 1})])
    out = build([survey(2, aircraft=321, scores={14: 1}), survey(3, aircraft=None, scores={14: 1})], mode="DATA_ONLY")
    assert "321.0" not in kit.structure(out)["具名清單"]["型_0"]


@issue("v2.1 舊檔更新後，既有 CTU/IAD 資料列的區域仍為「其他」，與新資料分屬兩區")
def test_old_ctu_rows_get_the_new_region(build, old_engine):
    build([survey(1, city="CTU", scores={14: 1})], engine=old_engine("c7a5005"))
    out = build([survey(2, city="CTU", scores={14: 1})], mode="DATA_ONLY")
    assert kit.structure(out)["具名清單"].keys() >= {"城_1"} and "城_2" not in kit.structure(out)["具名清單"]


@issue("使用者在明細頁加註欄位但沒有緊鄰資料時，更新以難懂的錯誤中止(緊鄰者正常)", pandas.errors.InvalidIndexError)
def test_note_column_apart_from_the_data(build):
    out = build([survey(1, scores={14: 1})])
    wb = openpyxl.load_workbook(out)
    ws = wb["滿意度明細"]
    ws.cell(1, ws.max_column + 3).value = "我的備註"
    wb.save(out)
    build([survey(2, scores={14: 1})], mode="DATA_ONLY")


@issue("勾選「一併保留子題（16.1 視為 16）」後，子題列的項目為空白，仍不計入任何分析，只增加「評分紀錄」筆數")
def test_kept_subitems_count_as_their_parent_item(build):
    data = [survey(1, scores={14: 1, 16.1: 3}, reasons={14: [("原因1", None)]})]
    out = build(data, EVA_CLEAN="1", EVA_CLEAN_HEADER="1", EVA_CLEAN_SUBITEMS="1")
    assert [c.value for c in openpyxl.load_workbook(out)["滿意度明細"]["L"]][1:] == ["報到櫃檯服務", "貴賓室人員服務"]
