# -*- coding: utf-8 -*-
"""獨立重算：由 LibreOffice 計算活頁簿公式，與 pandas 直接從原始問卷算出的答案逐格比對。"""
import json
import random
import re

import openpyxl
import pandas as pd
import pytest

import evakit as kit
from evakit import CABINS, Case, FACE_ORDER, FACES, random_surveys, survey

pytestmark = pytest.mark.slow
REGION = {"TPE": "台灣", "KHH": "台灣", "NRT": "東北亞", "BKK": "東南亞", "LAX": "北美", "IAD": "北美", "CTU": "中國/香港/澳門",
          "AMS": "歐洲/澳洲"}
DIMS = ["搭機年度", "區域", "起飛城市", "班機編號", "機型", "艙等", "會員卡別", "國籍", "性別", "填答來源"]
MERGED = {"機場臨櫃報到+登機服務": ["報到櫃檯服務", "登機服務"], "貴賓室服務": ["貴賓室人員服務", "貴賓室環境"]}
PAGES = {"互動查詢": 2, "問卷項目總覽": 10, "交叉分析": 9, "城市排行": 11, "原因解析": 7}     # 篩選標籤所在欄


# ============================ pandas 標準答案 ============================
def tables(surveys):
    """由原始問卷整理出滿意度與原因兩張表(規則獨立重寫，不經過引擎)。"""
    sat, rsn = (pd.DataFrame(r) for r in kit.raw_rows(surveys))
    sat["項目"] = sat["題號"].map(FACES)
    rsn["項目"] = rsn["關聯滿意度題目"].map({t: FACES[q] for q, t in kit.QTEXT.items()})
    rsn["原因"] = [d if pd.notna(d) and str(d).strip() else o for o, d in zip(rsn["選項"], rsn["細項1選項"])]
    sat["分數"] = pd.to_numeric(sat["分數"])
    out = []
    for df in (sat, rsn):
        df = df[(df["搭機年度"].astype(int) != 2025) | df["填答來源"].str.contains("EDM|EMD")].copy()
        df["搭機年度"] = df["搭機年度"].astype(int).astype(str)
        df["搭機月份"] = df["搭機月份"].astype(int)
        df["區域"] = df["起飛城市"].map(REGION).fillna("其他")
        df["艙等"] = df["艙等"].map(CABINS)
        for c in ("機型", "班機編號"):
            df[c] = df[c].astype(str)
        out.append(df)
    sat = out[0].drop_duplicates(["問卷編號", "項目", "搭機年度", "搭機月份", "起飛城市"])
    return sat, out[1].drop_duplicates()


def pick(df, sel, skip=()):
    mask = df["搭機月份"].between(*sel.get("月份", (1, 12)))
    for d, v in sel.items():
        if d == "項目":
            mask &= df["項目"].isin(MERGED.get(v, [v]))
        elif d != "月份" and d not in skip:
            mask &= df[d] == v
    return df[mask]


def mean(df):
    return "—" if len(df) <= 5 else df["分數"].mean()


# ============================ 活頁簿操作 ============================
def filter_cells(wb, sel):
    """各分頁輸入格：依標籤文字尋找，回傳 {(分頁, 儲存格): 值} 與各頁實際具有的維度。"""
    cells, has = {}, {}
    for page, col in PAGES.items():
        ws, has[page] = wb[page], set()
        for r in range(4, 20):
            name = {"滿意度項目": "項目", "搭機月份": "月份"}.get(ws.cell(r, col).value, ws.cell(r, col).value)
            has[page].add(name)
            if name not in sel or (name == "項目" and page != "互動查詢" and sel[name] in MERGED):
                has[page].discard(name)
                continue
            first = 4 if page == "互動查詢" else col + 1
            if name == "月份":
                first -= page == "互動查詢"
                cells[page, ws.cell(r, first).coordinate], cells[page, ws.cell(r, first + 1).coordinate] = sel[name]
            else:
                cells[page, ws.cell(r, first).coordinate] = sel[name]
    return cells, has


def close(got, want):
    if isinstance(got, tuple) and isinstance(want, tuple) and len(got) == len(want):
        return all(map(close, got, want))
    if isinstance(got, (int, float)) and isinstance(want, (int, float)):
        return abs(got - want) < 1e-9
    return got == want


def check(wb, sel, has, sat, rsn, targets):
    bad = []

    def eq(what, got, want):
        if not close(got, want):
            bad.append(f"{what}：試算表 {got!r}，標準答案 {want!r}")

    def share(df, cond):
        return cond(df["分數"]).mean() if len(df) else "—"
    # ---- 互動查詢 ----
    d, s, r = wb["互動查詢"], pick(sat, sel), pick(rsn, sel)
    avg = mean(s) if len(s) else "無資料"
    eq("平均", d["F7"].value, avg)
    eq("筆數", d["H7"].value, len(s))
    eq("滿意占比", d["J7"].value, share(s, lambda x: x >= 4))
    eq("待改善占比", d["F11"].value, share(s, lambda x: x <= 3))
    for i, score in enumerate((5, 4, 3, 2, 1)):
        eq(f"{score}分筆數", d[f"C{20 + i}"].value, int((s["分數"] == score).sum()))
        eq(f"{score}分占比", d[f"D{20 + i}"].value, share(s, lambda x: x == score))
    eq("分數合計", (d["C25"].value, d["D25"].value), (len(s), 1 if len(s) else 0))
    top = r["原因"].value_counts()
    names = [d[f"G{i}"].value for i in range(19, 29)]
    listed = [n for n in names if n != "—"]
    eq("TOP10 不重複", len(set(listed)), len(listed))
    eq("TOP10 次數", str([d[f"K{i}"].value for i in range(19, 29) if d[f"K{i}"].value not in ("—", 0)]),
       str(sorted(top, reverse=True)[:10]))
    for i, n in enumerate(names, 19):
        if n != "—":
            eq(f"TOP10 {n}", d[f"K{i}"].value, int(top.get(n, 0)))
    # ---- 達標狀態 ----
    year = sel.get("搭機年度", max(sat["搭機年度"]))
    goal = targets[year]
    if "項目" in sel:
        t = goal[sel["項目"]]
        ok = isinstance(avg, float) and t is not None
        eq("達標狀態", d["H11"].value, ("達標" if round(avg - t, 6) >= 0 else "未達標") if ok else "—")
    else:
        judged = {f: mean(s[s["項目"] == f]) for f in FACE_ORDER}
        judged = {f: round(v - goal[f], 6) >= 0 for f, v in judged.items() if v != "—" and goal[f] is not None}
        eq("達標狀態", d["H11"].value, f"{sum(judged.values())} / {len(judged)} 項達標" if judged else "—")
        missed = "、".join(f for f, v in judged.items() if not v)
        eq("未達標項目", d["H12"].value, "樣本不足或未設定目標值" if not judged else
           f"未達標：{missed}" if missed else "各項目皆達標")
    # ---- 問卷項目總覽 ----
    page = wb["問卷項目總覽"]
    s, r = (pick(x, {k: v for k, v in sel.items() if k in has["問卷項目總覽"]}) for x in (sat, rsn))
    for i, face in enumerate(FACE_ORDER, 5):
        x = s[s["項目"] == face]
        for c, want in (("C", mean(x)), ("D", len(x)), ("E", share(x, lambda v: v >= 4)),
                        ("F", share(x, lambda v: v == 3)), ("G", share(x, lambda v: v <= 3))):
            eq(f"總覽 {face} {c}", page[f"{c}{i}"].value, want)
        why = r[r["項目"] == face]["原因"].value_counts()
        if not len(why):
            eq(f"總覽 {face} 無原因", page[f"H{i}"].value, "—")
        else:
            eq(f"總覽 {face} 主因次數", int(why.get(page[f"H{i}"].value, 0)), int(why.max()))
    # ---- 交叉分析 ----
    page = wb["交叉分析"]
    s = pick(sat, {k: v for k, v in sel.items() if k in has["交叉分析"]})
    dim, seen = None, 0
    for row in range(2, page.max_row + 1):
        v = page.cell(row, 2).value
        if v and " × 服務" in str(v):
            dim = v.split(" ×")[0]
        elif dim and v and v != "平均滿意度分數" and not v.startswith("色彩"):
            for c, face in enumerate(FACE_ORDER, 3):
                eq(f"交叉 {dim}={v} {face}", page.cell(row, c).value, mean(s[(s[dim] == v) & (s["項目"] == face)]))
                seen += 1
    eq("交叉分析格數", seen, 5 * sum(sat[x].nunique() for x in ("會員卡別", "艙等", "機型", "區域")))
    # ---- 城市排行 ----
    page = wb["城市排行"]
    s = pick(sat, {k: v for k, v in sel.items() if k in has["城市排行"]})
    for i, city in enumerate(sorted(sat["起飛城市"].unique()), 5):
        eq("城市", (page.cell(i, 2).value, page.cell(i, 3).value), (city, REGION.get(city, "其他")))
        x = s[s["起飛城市"] == city]
        eq(f"城市 {city}", page.cell(i, 4).value, len(x))
        for c, face in enumerate(FACE_ORDER, 5):
            eq(f"城市 {city} {face}", page.cell(i, c).value, mean(x[x["項目"] == face]))
    # ---- 原因解析 ----
    page = wb["原因解析"]
    count = pick(rsn, {k: v for k, v in sel.items() if k in has["原因解析"]})["原因"].value_counts()
    every = sorted(rsn["原因"].unique())
    got = {page.cell(r, 3).value: page.cell(r, 4).value for r in range(6, 6 + len(every))}
    eq("原因解析", str(sorted(got.items())), str([(n, int(count.get(n, 0))) for n in every]))
    for x in range(6, 6 + len(every)):
        eq(f"原因占比 第 {x} 列", page.cell(x, 5).value, page.cell(x, 4).value / len_ if (len_ := int(count.sum())) else "—")
    eq("原因排名", [page.cell(x, 4).value for x in range(6, 6 + len(every))], sorted(got.values(), reverse=True))
    eq("原因合計", page.cell(6 + len(every), 4).value, int(count.sum()))
    # ---- 年度目標達成(不受篩選影響) ----
    page = wb["年度目標達成"]
    items = [("報到櫃檯服務",), ("登機服務",), ("貴賓室人員服務",), ("貴賓室環境",), ("客艙清潔",), *map(tuple, MERGED.values())]
    years = [page.cell(r, 2).value for r in range(6, 6 + len(targets))]
    eq("年度列", years, sorted(targets))
    for i, y in enumerate(years):
        for c, faces in enumerate(items, 3):
            x = sat[(sat["搭機年度"] == y) & sat["項目"].isin(faces)]
            eq(f"{y} {faces} 平均", page.cell(6 + i, c).value, mean(x))
            eq(f"{y} {faces} 人數", page.cell(6 + i + len(years) + 3, c).value, len(x))
    return bad


# ============================ 測試 ============================
DATA = (random_surveys(1, 260, 11, years=(2025, 2026), months=range(1, 13), srcs=("EDM", "Website", "EMD連結"),
                       cities=("TPE", "NRT", "BKK", "LAX", "CTU", "ZZZ"), aircraft=(321, "77M"), reasons=14)
        + random_surveys(261, 120, 12, years=(2027,), months=(1, 2, 3), cities=("TPE", "KHH", "IAD"), aircraft=(781,)))
DATA += DATA[:15] + [survey(900, 2026.0, 7.0, scores={14: "3"}, reasons={14: [("原因1", "細項甲"), ("原因1", " ")]})]
TARGETS = {"2027": [4.0, None, 3.5, 3.9, 3.0, 3.7, None]}


def goals():
    mod = kit.load_module(kit.ENGINE)
    table = {**mod.YEAR_TARGETS, **TARGETS}
    names = [c[0] if len(c) == 1 else n for n, c in mod.YEAR_ITEMS]
    return {y: dict(zip(names, v)) for y, v in table.items()}


def random_filters(seed, n):
    r = random.Random(seed)
    sat, _ = tables(DATA)
    out = [{}]
    for i in range(n - 1):
        base = sat.sample(1, random_state=seed * 100 + i).iloc[0]          # 取自實際存在的一列，避免全部落空
        sel = {d: base[d] for d in r.sample(DIMS, r.choice([0, 1, 1, 2, 3]))}
        if r.random() < .6:
            sel["項目"] = r.choice(FACE_ORDER + list(MERGED))
        if r.random() < .5:
            lo = r.randint(1, base["搭機月份"])
            sel["月份"] = (lo, r.randint(base["搭機月份"], 12))
        out.append(sel)
    return out


@pytest.mark.parametrize("how", ["full", "updated"])
def test_every_page_matches_pandas_for_random_filters(build, recalc, how):
    env = {"EVA_TARGETS": json.dumps(TARGETS)}
    if how == "full":
        out = build(DATA, **env)
    else:                                            # 逐月更新的檔案也要算對；分類須先出現於首檔
        seen, first, rest = set(), [], []
        for s in DATA:
            k = {(d, s["key"][d]) for d in ("起飛城市", "機型", "會員卡別", "艙等", "搭機年度")} | {
                ("原因", o) for x in s["reasons"].values() for o in x}
            (rest if k <= seen and s["key"]["問卷編號"] not in {f["key"]["問卷編號"] for f in first} else first).append(s)
            seen |= k
        assert len(rest) > 200
        build(first, **env)
        out = build(rest, mode="DATA_ONLY")
        assert "請以 FULL" not in build.log
    wb = openpyxl.load_workbook(out)
    sat, rsn = tables(DATA)
    filters = random_filters(3 if how == "full" else 4, 10)
    cases, has = [], []
    for sel in filters:
        cells, h = filter_cells(wb, sel)
        cases.append(Case(out, cells, {}))
        has.append(h)
    bad = [f"{sel} → {b}" for sel, h, (res, _) in zip(filters, has, recalc(cases))
           for b in check(res, sel, h, sat, rsn, goals())]
    assert not bad, "\n".join(bad[:20])


def test_linked_dropdowns_offer_exactly_the_matching_values(build, recalc):
    """v2.7：新增城市後，依區域/城市連動的城市、班機、機型…選單不得錯位；以 LibreOffice 求出選單實際選項。"""
    a, b = DATA[:120], [s for s in DATA[120:380] if s["key"]["起飛城市"] != "TPE"] + random_surveys(
        700, 30, 9, cities=("AMS", "KHH"), months=(8,))
    build(a)
    out = build(b, mode="DATA_ONLY")
    sat, _ = tables(a + b)
    wb = openpyxl.load_workbook(out)
    source = {(ws.title, c): d.formula1 for ws in wb for d in ws.data_validations.dataValidation for c in str(d.sqref).split()}
    cases, wants = [], []
    for region, city in [(None, None), ("台灣", None), ("歐洲/澳洲", None), ("中國/香港/澳門", None), ("其他", None),
                         ("台灣", "KHH"), (None, "AMS"), (None, "ZZZ")]:
        sel = {k: v for k, v in (("區域", region), ("起飛城市", city)) if v}
        cells, _ = filter_cells(wb, sel)
        probes, want = {}, {}
        for page, col in PAGES.items():
            for r in range(4, 20):
                dim = wb[page].cell(r, col).value
                ref = wb[page].cell(r, 4 if page == "互動查詢" else col + 1).coordinate
                if dim not in DIMS or dim in ("區域", "搭機年度"):
                    continue
                by_city = dim == "班機編號" and city and page != "城市排行"         # 城市排行沒有城市篩選
                x = sat[sat["起飛城市"] == city] if by_city else sat[sat["區域"] == region] if region else sat
                want[page, dim] = {"全部", *x[dim]}
                n = len(want[page, dim]) + 3
                probes.update({(page, dim, k): p for k, p in kit.options_probe(page, source[page, ref], n).items()})
        cases.append(Case(out, cells, probes))
        wants.append((sel, want))
    for (sel, want), (_, got) in zip(wants, recalc(cases)):
        for (page, dim), values in want.items():
            shown = [v for (p, d, _), v in got.items() if (p, d) == (page, dim) and v]
            assert sorted(shown) == sorted(values), (sel, page, dim)


def test_end_month_never_offers_months_before_start(build, recalc):
    """v2.11：迄月只列出不早於起月者。"""
    out = build(DATA[:40])
    wb = openpyxl.load_workbook(out)
    src = next(d.formula1 for d in wb["互動查詢"].data_validations.dataValidation if "D8" in str(d.sqref).split())
    cases = [Case(out, {("互動查詢", "C8"): lo}, kit.options_probe("互動查詢", src, 14)) for lo in (1, 7, 12)]
    for lo, (_, got) in zip((1, 7, 12), recalc(cases)):
        assert [int(v) for v in got.values() if v] == list(range(lo, 13))


@pytest.mark.parametrize("target, want, status", [
    (None, "無", "—"), (4.0, "綠", "達標"), (3.9, "綠", "達標"), (4.01, "紅", "未達標")])
def test_target_colour_and_status(build, recalc, target, want, status):
    """v2.2：目標留空不得被當成 0 而著成深綠；v2.8：達標狀態與目標值的差距。平均恰為 4.00。"""
    data = [survey(i, scores={14: 4 + (-1) ** i}) for i in range(1, 9)]
    out = build(data, EVA_TARGETS=json.dumps({"2026": [target] * 7}))
    wb = openpyxl.load_workbook(out)
    cases = {"互動查詢": "F7", "問卷項目總覽": "C5", "交叉分析": "C4", "城市排行": "E5", "年度目標達成": "C8"}
    probes, count = {}, {}
    for page, cell in cases.items():
        rules = [r for rng, rs in wb[page].conditional_formatting._cf_rules.items() for r in rs
                 if r.type == "expression" and cell in rng]
        rules.sort(key=lambda r: r.priority)
        anchor = {"年度目標達成": 2}.get(page, 0)      # 範圍自 2024 年(C6)起，取 2026 年那列
        for i, r in enumerate(rules):
            f = r.formula[0]
            if anchor:
                f = re.sub(r"\bC(\d+)", lambda m: f"C{int(m[1]) + anchor}", f)
            probes[page, i] = (page, f'IF({f},1,0)')
        for ref in set(re.findall(r"目標參照!\$[A-Z]+\$\d+", rules[0].formula[0])):
            probes[page, "目標為文字"] = (page, f"IF(ISTEXT({ref}),1,0)")
        count[page] = [r.dxf.fill.bgColor.rgb[-6:] for r in rules]
        assert len(rules) == 8
    (res, got), = recalc([Case(out, {("互動查詢", "D6"): "報到櫃檯服務"}, probes)])
    for page in cases:
        hit = next((c for i, c in enumerate(count[page]) if got[page, i] == 1), None)
        colour = "無" if hit is None else "綠" if int(hit[2:4], 16) > int(hit[:2], 16) else "紅"
        assert colour == want, page
        # 公式參照空白格時 Excel 會得到數字 0(LibreOffice 則保留為空)，故另檢查留空時結果必須是空字串
        assert got.get((page, "目標為文字"), int(target is None)) == int(target is None), page
    assert res["互動查詢"]["F7"].value == 4 and res["互動查詢"]["H11"].value == status
    if target is None:
        assert res["互動查詢"]["H12"].value == "未設定目標值"
        assert res["目標參照"]["C12"].value in (None, "")


def test_upgraded_blank_target_is_not_zero(build, recalc, old_engine):
    """舊檔留空的目標值，升級後同樣不得變成 0。"""
    out = build([survey(i, 2024) for i in range(1, 9)] + [survey(20, 2024, scores={14: 1})], engine=old_engine("c7a5005"))
    build([survey(30, 2024, scores={14: 5})], mode="DATA_ONLY")
    (res, got), = recalc([Case(out, {("互動查詢", "D6"): "貴賓室服務", ("互動查詢", "D7"): "2024"},
                            {"文字": ("互動查詢", "IF(ISTEXT(目標參照!$C$12),1,0)")})])
    assert res["互動查詢"]["H12"].value == "未設定目標值" and res["互動查詢"]["H11"].value == "—"
    assert got["文字"] == 1, "留空須為空字串，不得是數字 0"


# ============================ 著色與達標文字 ============================
def colour_probes(wb, page, cell):
    """條件式格式著色規則(依優先序)的檢查公式與底色；cell 須為該規則範圍的左上格。"""
    rules = sorted((r for rng, rs in wb[page].conditional_formatting._cf_rules.items() for r in rs
                    if r.type == "expression" and str(rng.sqref).split(":")[0] == cell), key=lambda r: r.priority)
    assert len(rules) == 8, (page, cell)
    return ({(page, i): (page, f"IF({r.formula[0]},1,0)") for i, r in enumerate(rules)},
            [r.dxf.fill.bgColor.rgb[-6:] for r in rules])


def colour(got, page, fills):
    return next((c for i, c in enumerate(fills) if got[page, i] == 1), None)


def test_colour_bands_and_gap_text(build, recalc):
    """平均 4.00；離目標越遠顏色越深，文字說明高於/低於多少(v2.8)。目標值於 Excel 內修改後即時生效。"""
    out = build([survey(i, scores={14: 4 + (-1) ** i}) for i in range(1, 9)])
    wb = openpyxl.load_workbook(out)
    probes, fills = colour_probes(wb, "互動查詢", "F7")
    want = [(3.7, "1B7E3F", "高於目標 0.30 分（目標 3.70）"), (3.88, "4CAE6A", "高於目標 0.12 分（目標 3.88）"),
            (3.95, "86CF9C", "高於目標 0.05 分（目標 3.95）"), (3.997, "CDEBD6", "高於目標 不到 0.01 分（目標 4.00）"),
            (4, "CDEBD6", "與目標值相同（目標 4.00）"), (4.02, "F7D6D4", "低於目標 0.02 分（目標 4.02）"),
            (4.08, "ED9C97", "低於目標 0.08 分（目標 4.08）"), (4.15, "DE6A63", "低於目標 0.15 分（目標 4.15）"),
            (4.5, "B5261E", "低於目標 0.50 分（目標 4.50）")]
    cases = [Case(out, {("互動查詢", "D6"): "報到櫃檯服務", ("年度目標達成", "C22"): t}, probes) for t, _, _ in want]
    for (t, fill, text), (res, got) in zip(want, recalc(cases)):
        assert colour(got, "互動查詢", fills) == fill, t
        assert res["互動查詢"]["H12"].value.replace(" ", "") == text.replace(" ", ""), t
        assert res["互動查詢"]["H11"].value == ("達標" if t <= 4 else "未達標")


def test_page_colours_follow_their_own_year_filter(build, recalc):
    """v2.4：各頁依自己的年度篩選取用當年度目標值；「全部」用資料中最新年度。平均 4.40，2025 目標 4.37、2026 目標 4.49。"""
    data = [survey(y * 100 + i, y, scores={14: 5 if i % 5 < 2 else 4}, reasons={}) for y in (2025, 2026) for i in range(10)]
    out = build(data + [survey(1, 2024, scores={14: 1})])
    wb = openpyxl.load_workbook(out)
    pages = {"互動查詢": "F7", "問卷項目總覽": "C5", "交叉分析": "C4", "城市排行": "E5"}
    probes, fills = {}, {}
    for page, cell in pages.items():
        p, fills[page] = colour_probes(wb, page, cell)
        probes.update(p)
    want = {"2025": "86CF9C", "2026": "ED9C97"}
    results = recalc([Case(out, {**filter_cells(wb, {"搭機年度": y})[0], ("互動查詢", "D6"): "報到櫃檯服務"}, probes) for y in want])
    for (y, fill), (_, got) in zip(want.items(), results):
        assert {p: colour(got, p, fills[p]) for p in pages} == dict.fromkeys(pages, fill), y


def test_start_month_after_end_month_is_highlighted(build, recalc):
    """v2.11：五個分頁的起月晚於迄月時以紅底提醒。"""
    out = build(DATA[:40])
    wb = openpyxl.load_workbook(out)
    probes = {ws.title: (ws.title, f"IF({r.formula[0]},1,0)") for ws in wb
              for rs in ws.conditional_formatting._cf_rules.values() for r in rs
              if r.formula and re.fullmatch(r"\$[A-Z]+\$\d+[<>]\$[A-Z]+\$\d+", r.formula[0])}
    assert probes.keys() == PAGES.keys()
    cases = [Case(out, filter_cells(wb, {"月份": m})[0], probes) for m in ((9, 3), (3, 9), (5, 5))]
    assert [set(got.values()) for _, got in recalc(cases)] == [{1}, {0}, {0}]
