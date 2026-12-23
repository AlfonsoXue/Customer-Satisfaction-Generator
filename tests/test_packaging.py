# -*- coding: utf-8 -*-
"""打包相關的歷次錯誤：批次檔被 cmd 誤讀、檔名不符、漏裝套件、漏打包隱含模組。"""
import ast
import re
import sys

import pytest

import evakit as kit

BAT, SPEC, BUILD = (kit.ROOT / n for n in ("build_exe.bat", "EVA_Dashboard.spec", "build_exe.py"))
PIP_NAME = {"PIL": "pillow", "win32com": "pywin32", "msoffcrypto": "msoffcrypto-tool"}      # 模組名 → 套件名


def build_exe():
    return kit.load_module(BUILD)


def third_party(path):
    """原始碼(含函式內)匯入的第三方模組。"""
    mods = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            mods |= {a.name.split(".")[0] for a in node.names}
        elif isinstance(node, ast.ImportFrom) and not node.level:
            mods.add(node.module.split(".")[0])
    return mods - set(sys.stdlib_module_names) - {"build_dashboard"}


def test_bat_is_ascii_with_crlf():
    """c7a5005：cmd 讀取含中文的批次檔會錯位，把訊息片段當成指令執行。"""
    data = BAT.read_bytes()
    assert data.isascii()
    assert data.count(b"\n") == data.count(b"\r\n") > 0
    assert re.search(r"^\*\.bat\s+-text", (kit.ROOT / ".gitattributes").read_text(encoding="utf-8"), re.M)


def test_bat_labels_and_script_exist():
    text = BAT.read_text(encoding="ascii")
    labels = set(re.findall(r"^:(\w+)", text, re.M))
    assert set(re.findall(r"goto (\w+)", text)) <= labels
    scripts = set(re.findall(r"[\w.]+\.py\b", text)) - {"py"}
    assert scripts and all((kit.ROOT / s).exists() for s in scripts)


def test_required_files_exist_and_match_spec():
    """4d21658：檔名改回打包所需名稱。"""
    required = build_exe().REQUIRED
    assert all((kit.ROOT / f).is_file() for f in required)
    spec = SPEC.read_text(encoding="utf-8")
    entry, icon = re.search(r"Analysis\(\s*\['([^']+)'\]", spec)[1], re.search(r"icon='([^']+)'", spec)[1]
    assert {entry, icon, SPEC.name, "build_dashboard.py"} <= set(required)


def test_missing_icon_stops_before_installing(tmp_path, monkeypatch, capsys):
    """c7a5005：缺 eva.ico 時直接提示缺檔，不進行安裝與打包。"""
    mod = build_exe()
    for f in mod.REQUIRED:
        if f != "eva.ico":
            (tmp_path / f).write_text("")
    monkeypatch.setattr(mod, "__file__", str(tmp_path / "build_exe.py"))
    monkeypatch.setattr(mod.subprocess, "call", lambda *a, **k: pytest.fail("缺檔時不應執行安裝或打包"))
    monkeypatch.chdir(tmp_path)
    assert mod.main() == 1
    assert "[缺檔] eva.ico" in capsys.readouterr().out


@pytest.mark.parametrize("source", [kit.ENGINE, kit.GUI], ids=["engine", "gui"])
def test_every_import_is_installed_by_build(source, monkeypatch):
    """4d21658：打包工具漏裝 pillow、msoffcrypto-tool、pywin32。"""
    text = BUILD.read_text(encoding="utf-8")
    installed = set(re.findall(r'"([\w-]+)(?:==[\w.]+)?"', text))
    need = {PIP_NAME.get(m, m) for m in third_party(source)} - {"numpy"}      # numpy 為 pandas 必要相依，一併安裝
    assert need <= installed, need - installed


def test_spec_bundles_hidden_modules(monkeypatch):
    """01f23ce：PIL._tkinter_finder 與 customtkinter 主題檔不會被自動偵測。實際執行 .spec 檢查其結果。"""
    pytest.importorskip("customtkinter")
    hooks = pytest.importorskip("PyInstaller.utils.hooks")
    monkeypatch.setattr(hooks, "collect_all", lambda pkg: ([(pkg, pkg)], [], [f"{pkg}.hidden"]))
    got = {}

    class Fake:
        pure = scripts = binaries = datas = None

        def __init__(self, *a, **k):
            got.setdefault(type(self).__name__, k)
    names = {n: type(n, (Fake,), {}) for n in ("Analysis", "PYZ", "EXE")}
    exec(compile(SPEC.read_text(encoding="utf-8"), str(SPEC), "exec"), names)
    a = got["Analysis"]
    assert {"build_dashboard", "PIL._tkinter_finder", "customtkinter.hidden", "openpyxl.hidden"} <= set(a["hiddenimports"])
    assert {("customtkinter", "customtkinter"), ("openpyxl", "openpyxl")} <= set(a["datas"])
    assert not {"build_dashboard", "customtkinter", "PIL"} & set(a["excludes"])


def test_version_shown_matches_readme():
    gui = kit.GUI.read_text(encoding="utf-8")
    assert f"({re.search(r'^APP_VER = .([^\"]+)', gui, re.M)[1]})" in (kit.ROOT / "README.md").read_text(encoding="utf-8")
