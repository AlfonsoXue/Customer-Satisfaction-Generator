# -*- coding: utf-8 -*-
"""Hypothesis 屬性測試：以隨機產生的問卷與設定檢查不變條件，失敗時自動縮成最小反例。"""
import json
import re

import openpyxl
import pytest
from hypothesis import assume, given, settings
from hypothesis import strategies as st

import evakit as kit
from evakit import survey
from test_update import structure

ENGINE = kit.load_module(kit.ENGINE)
NAMES = [n for n, _ in ENGINE.YEAR_ITEMS]


# ============================ 逐月更新 = 一次建立 ============================
values = dict(city=st.sampled_from(["TPE", "NRT", "CTU", "IAD", "ZZZ", "AMS"]), card=st.sampled_from(["NIL", "GC", "CE", "CG", "CD", "AA"]),
              flight=st.sampled_from(["BR001", "BR002", "101", "B7"]), aircraft=st.sampled_from(["321", "77M", "781"]),
              cabin=st.sampled_from("CKY"), nat=st.sampled_from(["TW", "US", "JP"]), sex=st.sampled_from("MF"),
              src=st.sampled_from(["EDM", "Website", "EMD連結"]))
answer = st.builds(lambda kw, scores, why: (kw, scores, why), st.fixed_dictionaries(values),
                   st.dictionaries(st.sampled_from([14, 16, 17, 18, 26]), st.integers(1, 5), min_size=1),
                   st.sampled_from(["原因1", "原因2", "細項 A", "Long reason text " * 4]))
month = st.tuples(st.sampled_from([(2024, 3), (2025, 12), (2026, 1), (2026, 2), (2026, 11), (2027, 1)]),
                  st.lists(answer, min_size=1, max_size=5))


def surveys_of(months):
    """各月第一份固定有一題 1 分且來源為 EDM(引擎需要至少一筆原因；2025 只計 EDM)。"""
    out, no = [], 0
    for (year, mon), answers in months:
        group = []
        for i, (kw, scores, why) in enumerate(answers):
            no += 1
            if i == 0:
                kw, scores = {**kw, "src": "EDM"}, {**scores, 14: 1}
            group.append(survey(no, year, mon, scores=scores,
                                reasons={q: [(why, None)] for q, s in scores.items() if s <= 3}, **kw))
        out.append(group)
    return out


@pytest.mark.slow
@settings(max_examples=15)
@given(st.lists(month, min_size=2, max_size=4, unique_by=lambda m: m[0]))
def test_any_monthly_split_equals_one_full_build(tmp_path_factory, months):
    d = tmp_path_factory.mktemp("p")
    groups = surveys_of(months)
    files = [kit.write_export(d / f"{i}.xlsx", g) for i, g in enumerate(groups)]
    kit.run_engine(files, d / "full.xlsx")
    kit.run_engine(files[0], d / "upd.xlsx")
    for f in files[1:]:
        log = kit.run_engine(f, d / "upd.xlsx", "DATA_ONLY")
    a, b = structure(d / "full.xlsx"), structure(d / "upd.xlsx")
    if any(s["key"]["搭機年度"] == 2025 and s["key"]["填答來源"] == "Website" for g in groups for s in g):
        for s in (a, b):                                     # 份數差異為已知問題，見 test_known_issues
            s["資料概況"].pop("問卷回覆份數")
            s["標題"].pop("互動查詢!A4")
    grown = a["清單頁"]["T"] != b["清單頁"]["T"]                  # 出現新原因：原因次數矩陣(T~Y)維持原樣，但必須提示重建
    assert grown == ("出現新的待改善原因" in log)
    if grown:
        for s in (a, b):
            s["清單頁"] = {k: v for k, v in s["清單頁"].items() if k not in "TUVWXY"}
    assert kit.diff(a, b) == []
    assert kit.package_problems(d / "full.xlsx") == kit.package_problems(d / "upd.xlsx") == []
    # 具名清單、清單欄與下拉彼此對齊：第 i 區域/城市的清單恰為該區域/城市出現過的值
    rows = list(openpyxl.load_workbook(d / "upd.xlsx")["滿意度明細"].iter_rows(values_only=True))
    recs = [dict(zip(rows[0], r)) for r in rows[1:]]
    regions, cities = b["清單頁"]["F"][2:], b["清單頁"]["E"][2:]
    for i, region in enumerate(regions, 1):
        assert set(b["具名清單"][f"城_{i}"]) == {"全部"} | {r["起飛城市"] for r in recs if r["區域"] == region}
        assert set(b["具名清單"][f"卡_{i}"]) == {"全部"} | {r["會員卡別"] for r in recs if r["區域"] == region}
    for j, city in enumerate(cities, 1):
        assert set(b["具名清單"][f"機城_{j}"]) == {"全部"} | {r["班機編號"] for r in recs if r["起飛城市"] == city}


@pytest.mark.slow
@settings(max_examples=12)
@given(st.lists(st.text(st.characters(codec="utf-8", exclude_categories=("C", "Z")), min_size=1, max_size=70), min_size=1, max_size=4, unique=True))
def test_any_reason_text_fits_its_column(tmp_path_factory, texts):
    from test_engine import check_reason_columns
    texts = [t for t in texts if not t.startswith("=") and t not in ("-", "nan", "None", "NaN")]
    assume(texts)
    d = tmp_path_factory.mktemp("w")
    f = kit.write_export(d / "a.xlsx", [survey(i, scores={14: 1}, reasons={14: [(t, None)]}) for i, t in enumerate(texts)])
    kit.run_engine(f, d / "o.xlsx")
    wb = openpyxl.load_workbook(d / "o.xlsx")
    assert [c.value for c in wb["原因明細"]["Q"]][1:] == texts
    check_reason_columns(wb, texts)


# ============================ 純函式 ============================
cards = st.lists(st.sampled_from(["CD", "CG", "CE", "GC", "NIL", "AA", "ZZ", "CF"]), unique=True)


@given(cards)
def test_card_order(values):
    got = ENGINE.order_cards(values)
    known = [v for v in got if v in ENGINE.CARD_ORDER]
    assert sorted(got) == sorted(values) and got == ENGINE.order_cards(reversed(got))
    assert known == [c for c in ("CD", "CG", "CE", "GC", "NIL") if c in values]
    assert got[:len(known)] == known and got[len(known):] == sorted(got[len(known):])


blank_or_target = st.one_of(st.none(), st.floats(1, 5))
years = st.integers(2020, 2035).map(str)


@given(st.dictionaries(years, st.lists(blank_or_target, min_size=len(NAMES), max_size=len(NAMES)), max_size=4), years)
def test_targets_carry_forward(custom, year):
    before = {k: list(v) for k, v in ENGINE.YEAR_TARGETS.items()}
    table = ENGINE.resolve_targets(json.dumps(custom))
    assert ENGINE.YEAR_TARGETS == before, "不得改到預設值"
    assert all(table[y] == v for y, v in custom.items()) and all(table[y] == v for y, v in before.items() if y not in custom)
    listed = [y for y in sorted(table) if y <= year]
    assert ENGINE.targets_for(year, table) == (table[listed[-1]] if listed else [None] * len(NAMES))


@given(st.one_of(st.none(), st.text(max_size=6), st.floats(), st.integers()))
def test_parse_target_never_turns_blank_or_bad_input_into_a_number(value):
    text = "" if value is None else str(value).strip()
    try:
        got = ENGINE.parse_target(value)
    except ValueError:
        assert text
        return
    assert (got is None) == (not text) and (got is None or 1 <= got <= 5)


@given(st.one_of(st.integers(0, 99999), st.text("0123456789 ２", max_size=6)))
def test_parse_year(value):
    text = str(value).strip()
    if re.fullmatch("20[0-9][0-9]", text):
        assert ENGINE.parse_year(value) == text
    else:
        with pytest.raises(ValueError):
            ENGINE.parse_year(value)


@given(st.lists(st.tuples(st.integers(0, 3000), st.floats(.1, 2), st.integers(0, 6000)), min_size=1, max_size=6))
def test_progress_is_monotonic_even_if_row_estimates_are_wrong(stages):
    """預估列數可能過少或過多；進度仍只增不減，且未完成前不得顯示 100%。"""
    seen = []
    p = ENGINE.Progress(lambda ratio, name: seen.append(ratio))
    p.plan([(str(i), rows, weight) for i, (rows, weight, _) in enumerate(stages)])
    for i, (_, _, actual) in enumerate(stages):
        p.stage(i)
        for _ in range(0, actual, 500):
            p.sent = float("-inf")                          # 不受 0.1 秒節流影響
            p.row(500)
    assert seen == sorted(seen) and 0 <= seen[0] and seen[-1] < 1
