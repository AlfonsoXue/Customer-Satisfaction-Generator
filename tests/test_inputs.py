# -*- coding: utf-8 -*-
"""輸入檔與執行方式：密碼檔、錯誤檔案的提示、一律清理、每月命令列作業、環境變數。"""

import openpyxl
import pytest

import evakit as kit
from evakit import random_surveys, survey
from test_engine import LOW, detail


def encrypt(src, dst, password):
    ooxml = pytest.importorskip("msoffcrypto.format.ooxml")
    with open(src, "rb") as fin, open(dst, "wb") as fout:
        ooxml.OOXMLFile(fin).encrypt(password, fout)
    return str(dst)


# ============================ 密碼檔 ============================
def test_password_protected_file(tmp_path, monkeypatch):
    """密碼正確時結果與未加密相同，且解開的暫存檔不得留下；密碼錯誤或未提供時明確提示。"""
    import tempfile
    temp = tmp_path / "temp"
    temp.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(temp))
    plain = kit.write_export(tmp_path / "in.xlsx", random_surveys(1, 15))
    locked = encrypt(plain, tmp_path / "locked.xlsx", "E09330")
    log = kit.run_engine(locked, tmp_path / "a.xlsx", EVA_FILE_PASSWORD="E09330")
    assert "E09330" not in log
    kit.run_engine(plain, tmp_path / "b.xlsx")
    assert kit.diff(kit.snapshot(tmp_path / "a.xlsx"), kit.snapshot(tmp_path / "b.xlsx")) == []
    with pytest.raises(RuntimeError, match="密碼.*不正確"):
        kit.run_engine(locked, tmp_path / "c.xlsx", EVA_FILE_PASSWORD="wrong")
    with pytest.raises(RuntimeError, match="尚未提供密碼"):
        kit.run_engine(locked, tmp_path / "c.xlsx")
    assert not (tmp_path / "c.xlsx").exists() and list(temp.iterdir()) == []


# ============================ 錯誤檔案 ============================
def test_wrong_files_give_clear_messages(tmp_path):
    out = tmp_path / "o.xlsx"
    openpyxl.Workbook().save(tmp_path / "other.xlsx")
    with pytest.raises(RuntimeError, match=r"other\.xlsx」中找不到工作表(.|\n)*實際工作表：Sheet"):
        kit.run_engine(tmp_path / "other.xlsx", out)
    (tmp_path / "web.xlsx").write_text("<html><table></table></html>")
    with pytest.raises(RuntimeError, match="HTML 表格"):
        kit.run_engine(tmp_path / "web.xlsx", out)
    good = kit.write_export(tmp_path / "in.xlsx", [survey(1, scores=LOW)])
    with pytest.raises(FileNotFoundError, match="找不到指定的輸入檔.*gone.xlsx"):
        kit.run_engine([good, tmp_path / "gone.xlsx"], out)
    assert not out.exists()


# ============================ 清理 ============================
def test_forced_clean_options(build):
    """一律清理：依指定標題列與題號；子題預設移除，勾選後保留。"""
    s = [survey(i, scores={14: 2, 16: 4, 16.1: 3, 26: 5}, reasons={14: [("原因1", None)]}) for i in range(1, 4)]
    kw = dict(write=dict(preface=("說明",)), EVA_CLEAN="1", EVA_CLEAN_HEADER="2", EVA_CLEAN_KEEP="14,16")
    out = build(s, **kw)
    assert {(r["問卷編號"], r["構面"], r["分數"]) for r in detail(out)} == {
        (i, n, v) for i in (1, 2, 3) for n, v in (("報到櫃檯服務", 2), ("貴賓室人員服務", 4))}
    assert "滿意度 12→6 列" in build.log
    build(s, EVA_CLEAN_SUBITEMS="1", **kw)
    assert "滿意度 12→9 列" in build.log


# ============================ 執行方式 ============================
def test_monthly_run_without_arguments(tmp_path):
    """檔案開頭說明的每月作業：讀取「RAW DATA」全部 DataExport 檔，輸出到資料庫根目錄並自動命名。"""
    raw = tmp_path / "RAW DATA"
    raw.mkdir()
    kit.write_export(raw / "DataExportAPR2026.xlsx", [survey(1, month=4, scores=LOW)])
    kit.write_export(raw / "其他.xlsx", [survey(9, month=9, scores=LOW)])
    mod = kit.load_module(kit.ENGINE)

    def run():
        with kit.engine_env(EVA_DB_ROOT=str(tmp_path)):
            mod.main()
        return {f.name for f in tmp_path.glob("*.xlsx")}
    one, every = "EVA_旅客滿意度互動分析_2026年4月.xlsx", "EVA_旅客滿意度互動分析_全期間.xlsx"
    assert run() == {one}
    kit.write_export(raw / "DataExportMAY2026.xlsx", [survey(2, month=5, scores=LOW)])
    assert run() == {one, every}
    assert {r["問卷編號"] for r in detail(tmp_path / every)} == {1, 2}


def test_update_mode_without_existing_file_and_forced_rebuild(build):
    """DATA_ONLY 但匯出檔不存在 → 建立全部頁籤；EVA_REBUILD=1 → 即使 DATA_ONLY 也重建。"""
    a, b = [survey(1, month=4, scores=LOW)], [survey(2, month=5, scores=LOW)]
    out = build(a, mode="DATA_ONLY")
    assert kit.diff(kit.snapshot(out), kit.snapshot(build(a, out="full.xlsx"))) == []
    build(b, mode="DATA_ONLY", EVA_REBUILD="1")
    assert {r["問卷編號"] for r in detail(out)} == {2}


def test_edm_rule_settings(build):
    """2025 年只計 EDM：不分大小寫；來源字樣與年度可由環境變數指定。"""
    data = [survey(1, 2025, src="edm", scores=LOW), survey(2, 2025, src="Website", scores=LOW),
            survey(3, 2024, src="Website", scores=LOW)]

    def ids(**env):
        return {r["問卷編號"] for r in detail(build(data, **env))}
    assert ids() == {1, 3}
    assert ids(EVA_EDM_SOURCE="web") == {2, 3}
    assert ids(EVA_EDM_ONLY_YEARS="2024 2025") == {1}


def test_unknown_cabin_is_kept(build):
    out = build([survey(1, cabin="Y", scores=LOW), survey(2, cabin="F", scores=LOW)])
    assert {r["問卷編號"]: r["艙等"] for r in detail(out)} == {1: "經濟艙(Y)", 2: "F"}


def test_worker_reports_out_of_memory(monkeypatch):
    """str(MemoryError()) 為空字串，須另給訊息，否則會被當成成功。"""
    import gc
    import sys
    mod, sent = kit.load_module(kit.ENGINE), []

    class Conn:
        send = staticmethod(sent.append)
        close = staticmethod(lambda: None)
    monkeypatch.setattr(mod, "main", lambda: (_ for _ in ()).throw(MemoryError()))
    for name in ("stdout", "stderr", "argv"):
        monkeypatch.setattr(sys, name, getattr(sys, name))         # run_job 會改寫，結束後還原
    try:
        mod.run_job(Conn, {})
    finally:
        gc.enable()
    assert sent[-1][0] == "done" and "記憶體不足" in sent[-1][1]
