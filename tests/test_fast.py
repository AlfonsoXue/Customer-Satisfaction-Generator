# -*- coding: utf-8 -*-
"""大型明細快速讀寫：與原本逐格讀寫(EVA_FAST=0)相比，輸出檔內容須逐位元相同。"""
import datetime as dt
import random
import re
import zipfile
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

import evakit as kit
from bench import parts
from evakit import random_surveys, survey

MOD = kit.load_module(kit.ENGINE)
NASTY = ["NA", "", "  x ", "\u3000", "a&b<c>\"'", "007", "1e3", "nan", "行\n二", "=1+1", "#N/A", "_x000D_", "😀", "長" * 300,
         1.5, 3.0, 0, 1, -1, 1e-7, 2.5e20, 20251001123456789, True, False, None, dt.datetime(2026, 5, 1, 3, 4), dt.time(3, 4)]


@pytest.fixture
def both(tmp_path, monkeypatch):
    """以兩種路徑各執行一次並比對；used 記錄快速路徑是否真的採用。"""
    used = []
    for name in ("fast_read_excel", "fast_load"):
        real = getattr(MOD, name)

        def spy(*a, _real=real, _name=name, **k):
            r = _real(*a, **k)
            used.append((_name, r is not None))
            return r
        monkeypatch.setattr(MOD, name, spy)

    def _both(inputs, name, mode="FULL", old=None, **env):
        outs, logs = [], []
        for fast in (False, True):
            out = tmp_path / f"{name}_{fast}.xlsx"
            if old:
                out.write_bytes(old[fast].read_bytes())
            monkeypatch.setattr(MOD, "FAST", fast)
            used.clear()
            log = kit.run_engine(inputs, out, mode, **env)
            logs.append(re.sub(r"大小=\d+ bytes", "", log.replace(str(out), "OUT")))
            outs.append(out)
        a, b = map(parts, outs)
        assert a.keys() == b.keys()
        if a["xl/styles.xml"] != b["xl/styles.xml"]:             # 多種日期格式並存時只差樣式編號順序 → 改比實際內容
            assert kit.diff(kit.snapshot(outs[0]), kit.snapshot(outs[1])) == []
        else:
            assert [n for n in a if a[n] != b[n]] == []
        assert logs[0] == logs[1]
        with zipfile.ZipFile(outs[1]) as z:
            assert z.testzip() is None
        return outs
    _both.used = used
    return _both


def dirty(path, surveys, seed):
    """在非關鍵欄位隨機放入各種難處理的值。"""
    kit.write_export(path, surveys)
    r = random.Random(seed)
    wb = openpyxl.load_workbook(path)
    for ws in wb:
        heads = [c.value for c in ws[1]]
        for col in ("國籍", "會員卡別", "性別", "機型", "選項", "細項1選項"):
            for _ in range(r.choice([0, 2, 6]) if col in heads else 0):
                ws.cell(r.randint(2, ws.max_row), heads.index(col) + 1).value = r.choice(NASTY)
        if seed % 2:
            ws.cell(1, len(heads) + 1, "填答日期")
            for row in range(2, ws.max_row + 1):
                ws.cell(row, len(heads) + 1, dt.datetime(2026, 5, 1 + row % 28))
    wb.save(path)
    return str(path)


def test_ordinary_files_use_the_fast_path(both, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", random_surveys(1, 30))
    b = kit.write_export(tmp_path / "b.xlsx", random_surveys(100, 30, months=(6,)))
    old = both([a], "full")
    assert both.used and all(ok for _, ok in both.used)
    assert parts(old[0])["xl/styles.xml"] == parts(old[1])["xl/styles.xml"]
    both([b], "upd", "DATA_ONLY", old)
    assert ("fast_load", True) in both.used and all(ok for _, ok in both.used)


@pytest.mark.slow
@pytest.mark.parametrize("seed", range(8))
def test_random_nasty_values(both, tmp_path, seed):
    a = dirty(tmp_path / "a.xlsx", random_surveys(1, 25, seed), seed)
    b = dirty(tmp_path / "b.xlsx", random_surveys(50, 25, seed, months=(6,)), seed + 1)
    try:
        old = both([a], "full")
        both([b], "upd", "DATA_ONLY", old)
    except TypeError as e:                                      # 既有錯誤：見 test_known_issues.py
        assert "'<' not supported" in str(e)


@pytest.mark.parametrize("details", [[1, True, "1", 2, "2", False, 0, "x"], ["  ", "\u3000", "x"], [dt.date(2026, 5, 1), dt.time(3), "x"]],
                         ids=["bool-int", "spaces", "dates"])
def test_mixed_reason_values(both, tmp_path, details):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(i, scores={14: 1}, reasons={14: [("r", v)]}) for i, v in enumerate(details, 1)])
    b = kit.write_export(tmp_path / "b.xlsx", random_surveys(50, 9))
    both([b], "upd", "DATA_ONLY", both([a], "full"))


def test_long_survey_numbers(both, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(20251001123456789 + i, scores={14: 1}) for i in range(9)])
    both([a], "again", "DATA_ONLY", both([a], "full"))


def test_date_column_does_not_force_the_slow_path(both, tmp_path):
    both([dirty(tmp_path / "a.xlsx", random_surveys(1, 5), 1)], "full")
    df = pd.DataFrame({"d": [dt.datetime(2026, 5, 1), None], "t": ["x", "y"]})
    df.to_excel(tmp_path / "d.xlsx", index=False)
    MOD.FAST = True
    got = MOD.fast_read_excel(str(tmp_path / "d.xlsx"), "Sheet1")
    pd.testing.assert_frame_equal(got, pd.read_excel(tmp_path / "d.xlsx", engine="openpyxl"))


@pytest.mark.parametrize("change", ["header-style", "cell-style", "comment", "formula", "gap"])
def test_report_edited_by_the_user(both, tmp_path, change):
    a = kit.write_export(tmp_path / "a.xlsx", random_surveys(1, 20))
    b = kit.write_export(tmp_path / "b.xlsx", random_surveys(50, 20, months=(6,)))
    old = both([a], "full")
    for p in old:
        wb = openpyxl.load_workbook(p)
        ws = wb["滿意度明細"]
        if change == "header-style":
            ws.row_dimensions[1].font = openpyxl.styles.Font(bold=True)
        elif change == "cell-style":
            ws["B3"].fill = openpyxl.styles.PatternFill("solid", fgColor="FFFF00")
            ws.row_dimensions[4].height = 30
        elif change == "comment":
            ws["B3"].comment = openpyxl.comments.Comment("備註", "me")
        elif change == "formula":
            ws["C5"] = '="T"&"W"'
        else:
            ws.delete_rows(5, 2)
        wb.save(p)
    both([b], "upd", "DATA_ONLY", old)
    assert ("fast_load", change not in ("comment", "formula")) in both.used


def test_cleaned_copy_equals_pandas_output(tmp_path):
    """另存的清理檔：快速寫出與 DataFrame.to_excel 逐位元相同。"""
    r = random.Random(3)
    for n in range(12):
        frames = {"甲": pd.DataFrame({c: [r.choice(NASTY[:-2] if n % 3 else NASTY) for _ in range(30)] for c in "abc"}, dtype=object),
                  "乙": pd.DataFrame({"x": range(5 * (n % 2)), "y": 1.5})}
        with pd.ExcelWriter(tmp_path / "p.xlsx", engine="openpyxl") as w:
            for name, df in frames.items():
                df.to_excel(w, sheet_name=name, index=False)
        MOD.FAST = True
        MOD.save_frames(str(tmp_path / "f.xlsx"), frames)
        assert parts(tmp_path / "p.xlsx") == parts(tmp_path / "f.xlsx")


def test_cleaned_copy_is_saved_and_reusable(both, tmp_path):
    src = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 20), preface=["CONFIDENTIAL", ""])
    out = both([src], "full", EVA_CLEAN="auto", EVA_CLEAN_SAVE="1", EVA_CLEAN_SAVE_DIR=str(tmp_path / "raw"))[1]
    saved = tmp_path / "raw" / "全球顧客滿意度 (MAY2026)_cleaned.xlsx"
    again = both([str(saved)], "again", EVA_CLEAN="auto")[1]
    assert parts(out) == parts(again)


# ============================ v3.4.0 覆核時找到的差異 ============================
def edit(paths, change):
    for p in paths:
        wb = openpyxl.load_workbook(p)
        change(wb)
        wb.save(p)


def rezip(src, dst, change):
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as b:
        for n in a.namelist():
            data = change(n, a.read(n))
            if data is not None:
                b.writestr(n, data)
    return str(dst)


def test_number_and_text_of_the_same_option(both, tmp_path):
    """機型 321 在 Excel 被轉成數字後，連動下拉不可出現兩個 321。"""
    a = kit.write_export(tmp_path / "a.xlsx", [survey(i, aircraft="321", scores={14: 1}) for i in range(1, 4)])
    b = kit.write_export(tmp_path / "b.xlsx", [survey(9, aircraft="321", scores={14: 1})])
    old = both([a], "full")
    edit(old, lambda wb: wb["滿意度明細"].__setitem__("G2", 321))
    out = both([b], "upd", "DATA_ONLY", old)[1]
    assert kit.structure(out)["具名清單"]["型_1"].count("321") == 1


def test_formatted_empty_rows_below_the_data(both, tmp_path):
    """資料下方有設定列高的空列時，新資料仍須緊接在資料後面。"""
    a, b, c = (kit.write_export(tmp_path / f"{i}.xlsx", [survey(i, scores={14: 1})]) for i in (1, 2, 3))
    old = both([a], "full")

    def heights(wb):
        for r in range(2, 31):
            wb["滿意度明細"].row_dimensions[r].height = 20
    edit(old, heights)
    out = both([c], "u2", "DATA_ONLY", both([b], "u1", "DATA_ONLY", old))[1]
    assert [r[0].value for r in openpyxl.load_workbook(out)["滿意度明細"].iter_rows(min_row=2, max_row=4)] == [1, 2, 3]


def test_default_style_is_a_date(both, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, scores={14: 1})])
    odd = rezip(a, tmp_path / "odd.xlsx", lambda n, d: re.sub(rb'(<cellXfs[^>]*><xf [^>]*?numFmtId=)"0"', rb'\1"14"', d)
                if n == "xl/styles.xml" else d)
    MOD.FAST = True
    assert MOD.fast_read_excel(odd, kit.SAT_SHEET) is None


@pytest.mark.parametrize("part", ["docProps/core.xml", "xl/styles.xml", "[Content_Types].xml", "tail"])
def test_damaged_input_is_still_refused(tmp_path, monkeypatch, part):
    """毀損的來源檔須像以前一樣報錯，且不動到既有報表。"""
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, scores={14: 1})])
    if part == "tail":
        bad = rezip(a, tmp_path / "bad.xlsx", lambda n, d: d + b"<junk" if "sheet1" in n else d)
        MOD.FAST = True
        assert MOD.fast_read_excel(bad, kit.SAT_SHEET) is None
        return
    bad = rezip(a, tmp_path / "bad.xlsx", lambda n, d: b"garbage" if n == part else d)
    out = tmp_path / "o.xlsx"
    out.write_bytes(b"keep")
    errors = []
    for fast in (False, True):
        monkeypatch.setattr(MOD, "FAST", fast)
        with pytest.raises(Exception) as e:
            kit.run_engine(bad, out)
        errors.append((type(e.value), str(e.value)))
    assert errors[0] == errors[1] and out.read_bytes() == b"keep"


def test_header_beyond_the_scanned_rows(tmp_path, monkeypatch):
    """標題列在第 15 列之後(空白列未寫入檔案)：掃描範圍以實際列號計。"""
    wb = openpyxl.Workbook()
    wb.active.title = "S"
    wb.active["A1"] = "x"
    wb.active["A20"], wb.active["B20"] = "題號", "分數"
    wb.save(tmp_path / "h.xlsx")
    MOD.FAST = True
    got = MOD.fast_read_excel(str(tmp_path / "h.xlsx"), "S", None, nrows=15)
    pd.testing.assert_frame_equal(got, pd.read_excel(tmp_path / "h.xlsx", header=None, nrows=15, engine="openpyxl"))


def test_update_of_other_extension_is_refused_as_before(tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, scores={14: 1})])
    kit.run_engine(a, tmp_path / "o.xls")
    with pytest.raises(openpyxl.utils.exceptions.InvalidFileException):
        kit.run_engine(a, tmp_path / "o.xls", "DATA_ONLY")


@pytest.mark.parametrize("mode", ["FULL", "DATA_ONLY"])
def test_failure_while_saving_keeps_the_existing_report(tmp_path, monkeypatch, mode):
    """儲存途中記憶體不足：既有報表須原封不動。"""
    a = kit.write_export(tmp_path / "a.xlsx", [survey(1, scores={14: 1})])
    b = kit.write_export(tmp_path / "b.xlsx", [survey(2, scores={14: 1})])
    out = tmp_path / "o.xlsx"
    kit.run_engine(a, out)
    before = out.read_bytes()

    def fail(*a, **k):
        raise MemoryError
        yield
    monkeypatch.setattr(MOD, "FAST", True)
    monkeypatch.setattr(MOD, "rows_xml", fail)
    with pytest.raises(MemoryError):
        kit.run_engine(b, out, mode)
    assert out.read_bytes() == before


def as_excel_saves(src, dst):
    """把內嵌文字改成 Excel 存檔時使用的共用字串表。"""
    table = {}

    def share(m):
        return b't="s"><v>%d</v></c>' % table.setdefault(m[1], len(table))

    def change(n, d):
        if n.startswith("xl/worksheets/sheet"):
            return re.sub(rb't="inlineStr"><is>(<t[^>]*>[^<]*</t>)</is></c>', share, d)
        if n == "[Content_Types].xml" and b"sharedStrings" not in d:
            d = d.replace(b"</Types>", b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.'
                          b'openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
        return None if n == "xl/sharedStrings.xml" else d
    rezip(src, dst, change)
    with zipfile.ZipFile(dst, "a", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/sharedStrings.xml", b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                   + b"".join(b"<si>%s</si>" % t for t in table) + b"</sst>")
    return str(dst)


def test_files_saved_by_excel_use_the_fast_path(both, tmp_path):
    a = kit.write_export(tmp_path / "a.xlsx", random_surveys(1, 20))
    b = kit.write_export(tmp_path / "b.xlsx", random_surveys(50, 20, months=(6,)))
    old = both([a], "full")
    xl = [Path(as_excel_saves(p, tmp_path / f"xl{i}.xlsx")) for i, p in enumerate(old)]
    out = both([b], "upd", "DATA_ONLY", xl)[1]
    assert ("fast_load", True) in both.used
    assert kit.diff(kit.snapshot(out), kit.snapshot(both([b], "ref", "DATA_ONLY", old)[1])) == []
    src = as_excel_saves(a, tmp_path / "in.xlsx")
    assert parts(both([src], "xl_in")[1]) == parts(old[1])
    assert both.used and all(ok for _, ok in both.used)
