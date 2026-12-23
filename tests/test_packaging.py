# -*- coding: utf-8 -*-
"""打包相關的歷次錯誤：批次檔被 cmd 誤讀、檔名不符、漏裝套件、漏打包隱含模組。"""
import ast
import re
import sys

import pytest

import evakit as kit

BAT, SPEC, BUILD = (kit.ROOT / n for n in ("build_exe.bat", "EVA_Dashboard.spec", "build_exe.py"))
PIP_NAME = {"PIL": "pillow", "win32com": "pywin32", "msoffcrypto": "msoffcrypto-tool",
            "PySide6": "PySide6-Essentials"}      # 模組名 → 套件名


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
    return mods - set(sys.stdlib_module_names) - {"build_dashboard", "eva_gui"}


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
            (tmp_path / f).parent.mkdir(parents=True, exist_ok=True)
            (tmp_path / f).write_text("")
    monkeypatch.setattr(mod, "__file__", str(tmp_path / "build_exe.py"))
    monkeypatch.setattr(mod.subprocess, "call", lambda *a, **k: pytest.fail("缺檔時不應執行安裝或打包"))
    monkeypatch.chdir(tmp_path)
    assert mod.main() == 1
    assert "[缺檔] eva.ico" in capsys.readouterr().out


@pytest.mark.parametrize("source", [kit.ENGINE, *sorted((kit.ROOT / "eva_gui").glob("*.py"))], ids=lambda p: p.name)
def test_every_import_is_installed_by_build(source, monkeypatch):
    """4d21658：打包工具漏裝 pillow、msoffcrypto-tool、pywin32。"""
    text = BUILD.read_text(encoding="utf-8")
    installed = set(re.findall(r'"([\w-]+)(?:==[\w.]+)?"', text))
    need = {PIP_NAME.get(m, m) for m in third_party(source)} - {"numpy"}      # numpy 為 pandas 必要相依，一併安裝
    assert need <= installed, need - installed


def test_every_interface_file_is_required():
    """介面拆成多個檔案：少放任何一個都要在打包前提示，而不是打包後才出錯。"""
    folder = kit.ROOT / "eva_gui"
    have = {p.relative_to(kit.ROOT).as_posix() for p in folder.rglob("*") if p.is_file() and p.suffix in (".py", ".png", ".jpg", ".svg")}
    assert have == {f for f in build_exe().REQUIRED if f.startswith("eva_gui/")}


def test_old_python_is_reported(monkeypatch, capsys):
    mod = build_exe()
    monkeypatch.setattr(mod.sys, "version_info", (3, 9, 0))
    monkeypatch.setattr(mod.subprocess, "call", lambda *a, **k: pytest.fail("版本不符時不應執行安裝或打包"))
    assert mod.main() == 1 and "3.10" in capsys.readouterr().out


def test_background_process_does_not_load_the_interface():
    """背景產生程序會重新載入主程式；若因此載入 PySide6，會白白增加啟動時間與記憶體。"""
    tree = ast.parse(kit.GUI.read_text(encoding="utf-8"))
    assert [n.names[0].name for n in tree.body if isinstance(n, (ast.Import, ast.ImportFrom))] == ["multiprocessing"]
    assert third_party(kit.RUNNER) == set()


def test_spec_bundles_hidden_modules(monkeypatch):
    """函式內才匯入的引擎與介面、介面圖片須明列；用不到的大型 Qt 檔案移除，但視窗必要的檔案須保留。"""
    hooks = pytest.importorskip("PyInstaller.utils.hooks")
    monkeypatch.setattr(hooks, "collect_all", lambda pkg: ([(pkg, pkg)], [], [f"{pkg}.hidden"]))
    keep = ["PySide6/Qt6Core.dll", "PySide6/Qt6Gui.dll", "PySide6/Qt6Widgets.dll",
            "PySide6/Qt6Svg.dll", "PySide6/plugins/platforms/qwindows.dll",
            "PySide6/plugins/imageformats/qjpeg.dll", "PySide6\\translations\\qtbase_zh_TW.qm", "eva_gui/assets/icon.png", "python3.dll"]
    drop = ["PySide6/opengl32sw.dll", "PySide6/Qt6Quick.dll", "PySide6/Qt6Pdf.dll", "PySide6\\translations\\qtbase_de.qm"]
    got = {}

    class Fake:
        pure = scripts = None

        def __init__(self, *a, **k):
            self.binaries = self.datas = [(n, n, "") for n in keep + drop]
            got.setdefault(type(self).__name__, (self, k))
    names = {n: type(n, (Fake,), {}) for n in ("Analysis", "PYZ", "EXE")}
    exec(compile(SPEC.read_text(encoding="utf-8"), str(SPEC), "exec"), names)
    a, options = got["Analysis"]
    assert {"build_dashboard", "eva_gui.window", "openpyxl.hidden"} <= set(options["hiddenimports"])
    assert {("eva_gui/assets", "eva_gui/assets"), ("openpyxl", "openpyxl")} <= set(options["datas"])
    assert not {"build_dashboard", "eva_gui", "PySide6", "PIL"} & set(options["excludes"])
    assert [e[0] for e in a.binaries] == [e[0] for e in a.datas] == keep
    assert got["EXE"][1]["upx"] is False


def test_version_shown_matches_readme():
    init = (kit.ROOT / "eva_gui" / "__init__.py").read_text(encoding="utf-8")
    assert f"({re.search(r'^APP_VER = .([^\"]+)', init, re.M)[1]})" in (kit.ROOT / "README.md").read_text(encoding="utf-8")
