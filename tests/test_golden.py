# -*- coding: utf-8 -*-
"""整本活頁簿正規化比對。

一般執行：            python -m pytest tests                    (只跑快的：-m "not slow"；平行：-n 2，需 pytest-xdist)
重構前後比對：        EVA_BASELINE=<git 版本或引擎檔路徑> python -m pytest tests/test_golden.py
                     未設定時以 HEAD 為基準，故重構途中(尚未提交)直接執行即可。
比對另一份程式副本：  EVA_TEST_ROOT=<資料夾> python -m pytest tests
"""
import copy
import os
from pathlib import Path

import openpyxl
import pytest
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import evakit as kit


@pytest.mark.slow
def test_output_identical_to_baseline_engine(tmp_path):
    """目前引擎與基準版本，對同一組情境(FULL、多檔、自訂目標、清理、逐月更新)的輸出與處理記錄須完全相同。"""
    ref = os.environ.get("EVA_BASELINE") or "HEAD"
    old = kit.engine_source(ref, tmp_path)
    if old is None:
        pytest.skip(f"取不到基準版本 {ref}")
    if Path(old).read_bytes().split() == kit.ENGINE.read_bytes().split():
        pytest.skip(f"引擎與基準版本 {ref} 相同，沒有可比對的變更；已提交的變更請以 EVA_BASELINE 指定重構前的版本")
    bad = kit.compare_engines(old, kit.ENGINE, tmp_path)
    assert not bad, "\n".join(f"[{k}] {line}" for k, v in bad.items() for line in v[:10])


@pytest.fixture(scope="module")
def sample(tmp_path_factory):
    d = tmp_path_factory.mktemp("golden")
    src = kit.write_export(d / "in.xlsx", kit.random_surveys(1, 25))
    kit.run_engine(src, d / "a.xlsx")
    return d, d / "a.xlsx", kit.snapshot(d / "a.xlsx")


CHANGES = {
    "值": lambda wb: wb["使用說明"].__setitem__("B2", "改"),
    "公式": lambda wb: wb["互動查詢"].__setitem__("F7", wb["互動查詢"]["F7"].value.replace("$H$7", "$H$8", 1)),
    "數字改文字": lambda wb: wb["滿意度明細"].__setitem__("M2", str(wb["滿意度明細"]["M2"].value)),
    "隱藏頁的值": lambda wb: wb["清單"].__setitem__("AN2", "x"),
    "字型": lambda wb: setattr(wb["城市排行"]["B5"], "font", Font(size=9)),
    "空白格底色": lambda wb: setattr(wb["城市排行"]["P40"], "fill", PatternFill("solid", fgColor="FF0000")),
    "數值格式": lambda wb: setattr(wb["互動查詢"]["F7"], "number_format", "0.0"),
    "欄寬": lambda wb: setattr(wb["原因解析"].column_dimensions["C"], "width", 41),
    "列高": lambda wb: setattr(wb["互動查詢"].row_dimensions[7], "height", 23),
    "隱藏欄": lambda wb: setattr(wb["互動查詢"].column_dimensions["N"], "hidden", False),
    "合併": lambda wb: wb["互動查詢"].merge_cells("B40:C40"),
    "下拉來源": lambda wb: setattr(wb["互動查詢"].data_validations.dataValidation[0], "formula1", "'清單'!$A$2:$A$3"),
    "新增下拉": lambda wb: wb["使用說明"].add_data_validation(DataValidation(type="list", formula1='"a"', sqref="F1")),
    "條件式格式": lambda wb: wb["城市排行"].conditional_formatting.add("A1", CellIsRule("equal", ["1"])),
    "具名範圍": lambda wb: setattr(wb.defined_names["城_0"], "attr_text", "清單!$AN$2:$AN$3"),
    "少一個具名範圍": lambda wb: wb.defined_names.__delitem__("城_0"),
    "圖片": lambda wb: wb["城市排行"]._images.clear(),
    "圖片位置": lambda wb: setattr(wb["城市排行"]._images[0].anchor._from, "col", 3),
    "凍結": lambda wb: setattr(wb["城市排行"], "freeze_panes", "A2"),
    "自動篩選": lambda wb: setattr(wb["滿意度明細"].auto_filter, "ref", "A1:N9"),
    "分頁顏色": lambda wb: setattr(wb["城市排行"].sheet_properties, "tabColor", "FF0000"),
    "分頁順序": lambda wb: wb.move_sheet("原因解析", -1),
    "分頁狀態": lambda wb: setattr(wb["清單"], "sheet_state", "visible"),
    "作用中分頁": lambda wb: setattr(wb, "active", 0),
    "格線": lambda wb: setattr(wb["城市排行"].sheet_view, "showGridLines", True),
}


def test_same_input_gives_same_workbook(sample):
    d, _, snap = sample
    kit.run_engine(d / "in.xlsx", d / "b.xlsx")
    assert kit.diff(snap, kit.snapshot(d / "b.xlsx")) == []


@pytest.mark.parametrize("change", CHANGES.values(), ids=CHANGES.keys())
def test_comparison_notices_every_kind_of_change(sample, tmp_path, change):
    """比對工具本身：重存不算差異，任何一種改動都必須被發現。"""
    _, path, snap = sample
    wb = openpyxl.load_workbook(path)
    wb.save(tmp_path / "same.xlsx")
    assert kit.diff(snap, kit.snapshot(tmp_path / "same.xlsx")) == []
    wb = openpyxl.load_workbook(path)                         # 含圖片的活頁簿只能存檔一次
    change(wb)
    wb.save(tmp_path / "changed.xlsx")
    assert kit.diff(snap, kit.snapshot(tmp_path / "changed.xlsx"))


def test_comparison_ignores_how_columns_are_grouped(sample, tmp_path):
    _, path, snap = sample
    import shutil
    grouped = kit.group_columns(shutil.copy(path, tmp_path / "g.xlsx"))
    assert kit.diff(snap, kit.snapshot(grouped)) == []


def test_diff_reports_missing_keys():
    a = {"x": {"1": (1, "a")}}
    b = copy.deepcopy(a)
    b["x"]["2"] = 3
    assert kit.diff(a, b) and kit.diff(b, a) and kit.diff({"x": 1}, {"x": "1"}) and not kit.diff(a, copy.deepcopy(a))
