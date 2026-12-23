# -*- coding: utf-8 -*-
"""測試共用工具：合成問卷資料、以環境變數執行真正的引擎、活頁簿正規化比對、LibreOffice 重算。

也可直接執行，供重構時比對：
  python tests/evakit.py diff A.xlsx B.xlsx                 比對兩個活頁簿
  python tests/evakit.py engines OLD NEW 輸出檔夾            兩版引擎跑同一組情境後比對(OLD/NEW 為路徑或 git 版本)
"""
import base64
import contextlib
import datetime
import hashlib
import importlib.util
import io
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import namedtuple
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

REPO = Path(__file__).resolve().parent.parent
# 受測程式所在資料夾；可指向另一份副本(驗證測試是否抓得到錯誤、或比對重構前後)
ROOT = Path(os.environ.get("EVA_TEST_ROOT") or REPO)
ENGINE = ROOT / "build_dashboard.py"
GUI = ROOT / "EVA_儀表板GUI.py"
RUNNER = ROOT / "eva_gui" / "runner.py"                # 介面中負責執行引擎的部分，不需要介面套件

SAT_SHEET = "滿意度題目(Satisfaction Question)"
RSN_SHEET = "非滿意度題目(Non Satisfaction Questio"
FACES = {14: "報到櫃檯服務", 16: "貴賓室人員服務", 17: "貴賓室環境", 18: "登機服務", 26: "客艙清潔"}
FACE_ORDER = [FACES[q] for q in (14, 16, 17, 18, 26)]
QTEXT = {14: "Check-in", 16: "Lounge staff", 17: "Lounge environment", 18: "Boarding", 26: "Cabin cleanliness"}
CABINS = {"C": "商務艙(C)", "K": "豪華經濟艙(K)", "Y": "經濟艙(Y)"}
KEYS = ["問卷編號", "會員卡別", "國籍", "搭機年度", "搭機月份", "班機編號", "機型", "艙等", "起飛城市", "填答來源", "性別"]
SAT_COLS = KEYS + ["題號", "題目", "分數"]
RSN_COLS = KEYS + ["關聯滿意度題目", "關聯滿意度分數", "選項", "細項1選項"]
ANALYSIS_SHEETS = ["使用說明", "互動查詢", "年度目標達成", "問卷項目總覽", "交叉分析", "城市排行", "原因解析"]


# ============================ 合成資料 ============================
def survey(no, year=2026, month=5, city="TPE", card="CG", nat="TW", flight="BR001", aircraft="77M", cabin="Y",
           src="EDM", sex="F", scores=None, reasons=None):
    """一份問卷。scores={題號: 分數}；reasons={題號: [(選項, 細項)]}，未給時 3 分以下自動填「原因1」。"""
    scores = {q: 5 for q in FACES} if scores is None else scores
    if reasons is None:
        reasons = {q: [("原因1", None)] for q, s in scores.items() if isinstance(s, (int, float)) and s <= 3}
    return dict(key=dict(zip(KEYS, [no, card, nat, year, month, flight, aircraft, cabin, city, src, sex])),
                scores=scores, reasons=reasons)


def random_surveys(first, count, seed=1, years=(2026,), months=(5,), cities=("TPE", "NRT", "BKK", "LAX"),
                   cards=("CD", "CG", "CE", "GC", "NIL"), aircraft=("321", "77M"), cabins="CKY", reasons=6,
                   srcs=("EDM",), nats=("TW", "US")):
    r = random.Random(seed)
    out = []
    for n in range(first, first + count):
        scores = {q: r.choice([1, 2, 3, 4, 4, 5, 5, 5]) for q in FACES}
        rs = {q: [(f"原因{r.randint(1, reasons)}", None)] for q, s in scores.items() if s <= 3}
        out.append(survey(n, r.choice(years), r.choice(months), r.choice(cities), r.choice(cards), r.choice(nats),
                          f"BR{r.randint(1, 12):03d}", r.choice(aircraft), r.choice(cabins), r.choice(srcs),
                          r.choice("MF"), scores, rs))
    return out


def raw_rows(surveys, qtext=None):
    """展開為來源檔兩個工作表的資料列(dict)。"""
    qtext = {**QTEXT, **(qtext or {})}
    sat, rsn = [], []
    for s in surveys:
        for q, v in s["scores"].items():
            sat.append({**s["key"], "題號": q, "題目": qtext.get(q, f"Question {q}"), "分數": v})
        for q, items in s["reasons"].items():
            for opt, detail in items:
                rsn.append({**s["key"], "關聯滿意度題目": qtext.get(q, f"Question {q}"),
                            "關聯滿意度分數": s["scores"].get(q), "選項": opt, "細項1選項": detail})
    return sat, rsn


def write_export(path, surveys, preface=(), qtext=None, extra_blank_col=False):
    """寫出 DataExport 格式；preface=標題列之前的文字列(例：浮水印)。"""
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = SAT_SHEET
    ws2 = wb.create_sheet(RSN_SHEET)
    for ws, cols, rows in zip((ws1, ws2), (SAT_COLS, RSN_COLS), raw_rows(surveys, qtext)):
        for line in preface:
            ws.append([line])
        ws.append(cols + ([None] if extra_blank_col else []))
        for row in rows:
            ws.append([row[c] for c in cols] + (["x"] if extra_blank_col else []))
    wb.save(path)
    return str(path)


def write_new_export(path, surveys, preface=("CONFIDENTIAL", "Do not copy"), wrong_link="10", basics=None):
    """寫出 2026/12 起的新版匯出格式：旅客資料獨立成頁籤，數字多為文字；「滿意度題目題號」刻意填錯。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sat, rsn = raw_rows(surveys)
    number = {v: k for k, v in QTEXT.items()}
    text = lambda v: None if v is None else str(v)
    pages = [("基本資料頁籤", ["問卷編號", "性別", "會員卡號", "會員卡別", "國籍", "搭機年度", "搭機月份", "搭機日期", "班機編號", "機型", "艙等",
                         "座位號碼", "起飛城市", "抵達城市", "中文姓名", "英文姓名", "年齡", "填答來源", "填寫日期"],
              [{**{k: text(v) for k, v in s["key"].items()}, "問卷編號": s["key"]["問卷編號"], "會員卡號": "3300000001",
                "搭機日期": "01", "座位號碼": "12A", "中文姓名": "王小明", "英文姓名": "WANG HSIAOMING", "抵達城市": "TPE"} for s in (surveys if basics is None else basics)]),
             (SAT_SHEET, ["問卷編號", "題號", "題目", "分數"], [{**r, "題號": text(r["題號"]), "分數": text(r["分數"])} for r in sat]),
             (RSN_SHEET, ["問卷編號", "滿意度題目題號", "非滿意度題號", "題目", "選項"],
              [{**r, "滿意度題目題號": wrong_link, "非滿意度題號": text(number[r["關聯滿意度題目"]]), "題目": "If you rated ..."} for r in rsn]),
             ("填答題(Free Format)", ["問卷編號", "滿意度題目題號", "填答題題號", "意見欄位"], [])]
    for name, cols, rows in pages:
        ws = wb.create_sheet(name)
        for line in preface:
            ws.append([line])
        ws.append(cols)
        for row in rows:
            ws.append([row.get(c) for c in cols])
    wb.save(path)
    return str(path)


# ============================ 執行引擎 ============================
def git_show(rev, name="build_dashboard.py"):
    """取得某版本的檔案內容；沒有 git 或該版本時回傳 None(測試據此略過)。"""
    try:
        r = subprocess.run(["git", "-C", str(REPO), "show", f"{rev}:{name}"], capture_output=True, timeout=60)
    except (OSError, subprocess.TimeoutExpired):
        return None
    return r.stdout if r.returncode == 0 else None


_modules = {}


def load_module(path, name=None):
    path = str(path)
    if path not in _modules:
        spec = importlib.util.spec_from_file_location(name or f"eva_{len(_modules)}", path)
        mod = importlib.util.module_from_spec(spec)
        dont, sys.dont_write_bytecode = sys.dont_write_bytecode, True
        try:
            spec.loader.exec_module(mod)
        finally:
            sys.dont_write_bytecode = dont
        _modules[path] = mod
    return _modules[path]


@contextlib.contextmanager
def engine_env(**env):
    """清掉所有 EVA_* 變數後只設定指定者；一律關閉「另存清理檔」，不碰公司網路資料夾。"""
    saved, argv = dict(os.environ), sys.argv
    for k in [k for k in os.environ if k.startswith("EVA_")]:
        del os.environ[k]
    os.environ.update({"EVA_CLEAN_SAVE": "0", **{k: v for k, v in env.items() if v is not None}})
    sys.argv = ["build_dashboard.py"]
    try:
        yield
    finally:
        os.environ.clear()
        os.environ.update(saved)
        sys.argv = argv


def run_engine(inputs, output, mode="FULL", engine=ENGINE, progress=None, **env):
    """以環境變數執行真正的引擎 main()，回傳處理記錄文字。"""
    mod = load_module(engine)
    inputs = [inputs] if isinstance(inputs, (str, Path)) else inputs
    log = io.StringIO()
    with engine_env(EVA_INPUT_FILES=os.pathsep.join(map(str, inputs)), EVA_OUTPUT_FILE=str(output),
                    EVA_UPDATE_MODE=mode, **env), contextlib.redirect_stdout(log):
        with mod.report_progress(progress) if progress else contextlib.nullcontext():
            try:
                mod.main()
            except SystemExit as e:                  # DATA_ONLY 以 sys.exit(0) 結束
                assert e.code in (0, None), log.getvalue()
    assert os.path.exists(output), log.getvalue()
    return log.getvalue()


# ============================ 活頁簿正規化 ============================
def _obj(o):
    """openpyxl 物件 → 可比較的內容(只留有設定的屬性)。"""
    if o is None or isinstance(o, (str, int, float, bool)):
        return o
    if isinstance(o, (list, tuple)):
        return tuple(_obj(x) for x in o)
    if type(o).__name__ == "Color":
        return ("Color", o.type, o.value, o.tint)
    names = list(getattr(o, "__attrs__", ())) + list(getattr(o, "__elements__", ()))
    out = tuple((n, _obj(getattr(o, n, None))) for n in dict.fromkeys(names) if getattr(o, n, None) not in (None, ()))
    return (type(o).__name__, out) if names else str(o)


def _cells(sqref):
    """範圍文字 → 正規化後排序的範圍清單。"""
    return tuple(sorted(str(sqref).split()))


def _values(ws, style_of):
    out = {}
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v is not None and not isinstance(v, (str, int, float, bool, datetime.datetime)):
                v = _obj(v) if hasattr(v, "__attrs__") else repr(v)     # 陣列公式、格式化文字
            style = style_of(c)
            extra = (c.comment.text if c.comment else None, c.hyperlink.ref if c.hyperlink else None)
            if v is not None or style or any(extra):
                out[c.coordinate] = (c.data_type if v is not None else None, v, style, extra)
    return out


def snapshot(path):
    """整本活頁簿的正規化內容：{區塊: {鍵: 值}}。樣式以實際屬性比較，與內部編號無關。"""
    wb = openpyxl.load_workbook(path, rich_text=True)
    cache = {}

    def style_of(c):
        if not c.has_style:
            return ()
        key = tuple(c._style)
        if key not in cache:
            cache[key] = (_obj(c.font), _obj(c.fill), _obj(c.border), _obj(c.alignment), c.number_format,
                          _obj(c.protection))
            if cache[key] == default:
                cache[key] = ()
        return cache[key]

    probe = openpyxl.Workbook().active["A1"]
    default = (_obj(probe.font), _obj(probe.fill), _obj(probe.border), _obj(probe.alignment), "General",
               _obj(probe.protection))
    snap = {"活頁簿": {
        "分頁順序與狀態": [(s.title, s.sheet_state) for s in wb.worksheets],
        "作用中分頁": wb.active.title,
        "具名範圍": {n: (d.attr_text, d.hidden) for n, d in wb.defined_names.items()},
        "計算設定": _obj(wb.calculation),
    }}
    for ws in wb.worksheets:
        dims = {}
        for key, d in ws.column_dimensions.items():      # 相鄰同寬的欄可能併成一筆，展開後再比
            for i in range(d.min or 0, min(d.max or 0, 400) + 1):
                dims[get_column_letter(i)] = (round(d.width, 4), d.hidden, d.outlineLevel)
        rows = {i: (d.height, d.hidden, d.outlineLevel) for i, d in ws.row_dimensions.items()
                if d.height is not None or d.hidden or d.outlineLevel}
        cond = [(_cells(rng.sqref), r.priority, r.type, r.operator, tuple(r.formula), r.stopIfTrue, _obj(r.dxf),
                 _obj(r.dataBar), _obj(r.colorScale)) for rng, rules in ws.conditional_formatting._cf_rules.items()
                for r in rules]
        cond.sort(key=lambda t: t[1])                    # 依優先序；編號本身不比
        snap[ws.title] = {
            "儲存格": _values(ws, style_of),
            "欄寬": dims, "列高": rows,
            "合併": sorted(str(m) for m in ws.merged_cells.ranges),
            "下拉選單": sorted(((_cells(d.sqref),) + tuple(
                (n, _obj(getattr(d, n))) for n in d.__attrs__ if n != "sqref") + (d.formula1, d.formula2)
                for d in ws.data_validations.dataValidation), key=repr),
            "條件式格式": [t[:1] + t[2:] for t in cond],
            "圖片": sorted((hashlib.sha1(i._data()).hexdigest(), repr(_obj(i.anchor))) for i in ws._images),
            "圖表數": len(ws._charts),
            "具名範圍": {n: d.attr_text for n, d in ws.defined_names.items()},
            "凍結": ws.freeze_panes, "自動篩選": _obj(ws.auto_filter),
            "檢視": (ws.sheet_view.showGridLines, ws.sheet_view.zoomScale, ws.sheet_view.tabSelected),
            "分頁屬性": _obj(ws.sheet_properties), "保護": _obj(ws.protection),
            "列印": (_obj(ws.page_setup), _obj(ws.page_margins), _obj(ws.print_options), ws.print_area,
                   ws.print_title_rows),
        }
    wb.close()
    return snap


def diff(a, b, limit=40, _path=""):
    """比對兩個 snapshot(或任意巢狀結構)，回傳差異文字清單；空清單=完全相同。"""
    out = []

    def walk(x, y, path):
        if len(out) >= limit or (x == y and type(x) is type(y)):
            return
        if isinstance(x, dict) and isinstance(y, dict):
            for k in list(x) + [k for k in y if k not in x]:
                if k not in x or k not in y:
                    out.append(f"{path}/{k}：{'只在 A' if k in x else '只在 B'} {str(x.get(k, y.get(k)))[:160]}")
                else:
                    walk(x[k], y[k], f"{path}/{k}")
                if len(out) >= limit:
                    return
        elif isinstance(x, (list, tuple)) and isinstance(y, (list, tuple)) and len(x) == len(y):
            for i, (p, q) in enumerate(zip(x, y)):
                walk(p, q, f"{path}[{i}]")
        else:
            out.append(f"{path}：{str(x)[:160]!r} ≠ {str(y)[:160]!r}")
    walk(a, b, _path)
    return out


def package_problems(path):
    """檢查會讓 Excel 顯示「檔案已損毀/需要修復」的結構問題。"""
    bad = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if len(names) != len(set(names)):
            bad.append("壓縮檔內有重複檔名")
        wbx = z.read("xl/workbook.xml").decode()
        if "#REF!" in wbx:
            bad.append("具名範圍含 #REF!")
        dxfs = z.read("xl/styles.xml").decode()
        n_dxf = len(re.findall(r"<dxf>|<dxf ", dxfs))
        for n in names:
            if not re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n):
                continue
            x = z.read(n).decode()
            spans = [(int(re.search(r'\bmin="(\d+)"', c)[1]), int(re.search(r'\bmax="(\d+)"', c)[1]))
                     for c in re.findall(r"<col [^>]*>", x)]
            for (a, b), (c, d) in zip(spans, spans[1:]):
                if c <= b or a > b:
                    bad.append(f"{n} 欄範圍重疊或未排序 {(a, b)} {(c, d)}")
            boxes = [range_boundaries(m) for m in re.findall(r'<mergeCell ref="([^"]+)"', x)]
            for i, p in enumerate(boxes):
                for q in boxes[i + 1:]:
                    if p[0] <= q[2] and q[0] <= p[2] and p[1] <= q[3] and q[1] <= p[3]:
                        bad.append(f"{n} 合併儲存格重疊 {p} {q}")
            for i in re.findall(r'dxfId="(\d+)"', x):
                if int(i) >= n_dxf:
                    bad.append(f"{n} dxfId {i} 不存在")
            if "#REF!" in x:
                bad.append(f"{n} 公式含 #REF!")
            for f in re.findall(r"<formula1>(.*?)</formula1>", x):
                if len(f) > 8192:
                    bad.append(f"{n} 下拉來源過長")
    return bad


# ============================ 清單 / 下拉 / 標題的可讀結構 ============================
def _resolve(wb, ref):
    """'清單'!$A$2:$A$9 → 值清單。"""
    sheet, rng = ref.lstrip("=").rsplit("!", 1)
    c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
    ws = wb[sheet.strip("'")]
    return [ws.cell(r, c).value for c in range(c1, c2 + 1) for r in range(r1, r2 + 1)]


def structure(path):
    """下拉、具名清單、清單頁與標題的內容(以實際選項值表示)；用於 DATA_ONLY 與 FULL 的比對。"""
    wb = openpyxl.load_workbook(path)
    wl = wb["清單"]
    out = {"具名清單": {n: _resolve(wb, d.attr_text) for n, d in wb.defined_names.items()}}
    dv = {}
    for ws in wb.worksheets:
        for d in ws.data_validations.dataValidation:
            src = d.formula1
            if re.fullmatch(r"=?'?清單'?!\$[A-Z]+\$\d+:\$[A-Z]+\$\d+", src or ""):
                src = _resolve(wb, src)
            for c in str(d.sqref).split():
                dv[f"{ws.title}!{c}"] = src
    out["下拉"] = dv
    cols = {}
    for col in wl.iter_cols():
        vals = [c.value for c in col]
        while vals and vals[-1] in (None, ""):
            vals.pop()
        if vals:
            cols[col[0].column_letter] = vals
    out["清單頁"] = cols
    out["標題"] = {f"{s}!{a}": wb[s][a].value for s, a in (
        ("使用說明", "B2"), ("使用說明", "B4"), ("互動查詢", "A1"), ("互動查詢", "A3"), ("互動查詢", "A4"),
        ("年度目標達成", "B2"), ("問卷項目總覽", "B2"))}
    out["資料概況"] = {wb["使用說明"].cell(r, 2).value: wb["使用說明"].cell(r, 3).value for r in range(7, 15)}
    out["篩選範圍"] = {s: wb[s].auto_filter.ref for s in ("滿意度明細", "原因明細")}
    return out


def group_columns(path):
    """模擬 Excel 存檔：相鄰且寬度相同的欄併成一筆 <col min max>。"""
    tmp = f"{path}.tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item)
            if item.filename.startswith("xl/worksheets/sheet"):
                def _merge(m):
                    out = []
                    for tag in re.findall(r"<col [^>]*/>", m[0]):
                        at = dict(re.findall(r'(\w+)="([^"]*)"', tag))
                        lo, hi = int(at.pop("min")), int(at.pop("max"))
                        if out and out[-1][2] == at and out[-1][1] == lo - 1:
                            out[-1][1] = hi
                        else:
                            out.append([lo, hi, at])
                    return "<cols>" + "".join(
                        f'<col min="{a}" max="{b}" ' + " ".join(f'{k}="{v}"' for k, v in at.items()) + "/>"
                        for a, b, at in out) + "</cols>"
                data = re.sub(r"<cols>.*?</cols>", _merge, data.decode(), flags=re.S).encode()
            zo.writestr(item, data)
    os.replace(tmp, path)
    return path


# ============================ LibreOffice 重算 ============================
SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")
Case = namedtuple("Case", "source cells probes")      # cells={(分頁, 儲存格): 值}；probes={名稱: (分頁, 公式)}


def recalc(cases, workdir):
    """對每個 Case 複製活頁簿、填入篩選值、附加檢查公式，再由 LibreOffice 一次重算。
    回傳 [(只含值的活頁簿, {probe 名稱: 值})]。檢查公式放在指定分頁的遠端空白格，故可直接使用該頁的相對參照。"""
    workdir = Path(tempfile.mkdtemp(dir=workdir))
    files, places, books = [], [], {}
    for i, case in enumerate(cases):
        if case.source not in books:
            books[case.source] = openpyxl.load_workbook(case.source)
            for ws in books[case.source]:
                ws._images.clear()                       # 圖片與計算無關，且 openpyxl 只能存一次
        wb = books[case.source]
        before = {}
        for (sheet, ref), v in case.cells.items():
            before[sheet, ref] = wb[sheet][ref].value
            wb[sheet][ref] = v
        where = {}
        for j, (name, (sheet, formula)) in enumerate(case.probes.items()):
            where[name] = (sheet, f"CZ{300 + j}")
            wb[sheet][where[name][1]] = "=" + formula.lstrip("=")
        f = workdir / f"c{i}.xlsx"
        wb.save(f)
        for (sheet, ref), v in [*before.items(), *((w, None) for w in where.values())]:       # 還原後供下一個 Case 使用
            wb[sheet][ref] = v
        files.append(str(f))
        places.append(where)
    out = workdir / "out"
    subprocess.run([SOFFICE, f"-env:UserInstallation=file://{workdir}/profile", "--headless", "--calc",
                    "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), *files],
                   check=True, capture_output=True, timeout=600)
    result = []
    for f, where in zip(files, places):
        wb = openpyxl.load_workbook(out / Path(f).name, data_only=True)
        result.append((wb, {n: wb[s][c].value for n, (s, c) in where.items()}))
    return result


def options_probe(sheet, source, count):
    """列出某下拉選單實際選項的檢查公式(前 count 項)。"""
    src = source.lstrip("=")
    return {k: (sheet, f'IFERROR(INDEX({src},{k + 1},1)&"","")') for k in range(count)}


# ============================ 新舊引擎比對情境 ============================
def scenario_inputs(workdir):
    d = Path(workdir)
    d.mkdir(parents=True, exist_ok=True)
    m1 = write_export(d / "m1.xlsx", random_surveys(1, 60, 1, months=(4, 5)))
    m2 = write_export(d / "m2.xlsx", random_surveys(61, 40, 2, months=(11,), cities=("TPE", "NRT", "SEA", "ZZZ"),
                                                    cards=("CD", "XX"), reasons=9))
    y = write_export(d / "y.xlsx", random_surveys(201, 60, 3, years=(2024, 2025, 2028), months=range(1, 13),
                                                  srcs=("EDM", "Website")))
    dirty = write_export(d / "dirty.xlsx", random_surveys(301, 20, 4) + [survey(330, scores={14: 4, 99: 1})],
                         preface=("EVA CONFIDENTIAL", ""), extra_blank_col=True)
    return m1, m2, y, dirty


def scenarios(inputs, workdir, run):
    """以 run(名稱, 輸入檔清單, 輸出檔, 模式, **環境變數) 執行一組涵蓋各模式的情境，回傳輸出檔清單。"""
    m1, m2, y, dirty = inputs
    d = Path(workdir)
    d.mkdir(parents=True, exist_ok=True)
    outs = []

    def go(name, *steps):
        out = d / f"{name}.xlsx"
        for i, (files, mode, env) in enumerate(steps):
            run(f"{name}#{i}", files, out, mode, **env)
        outs.append(out)
    go("full", ([m1], "FULL", {}))
    go("full_multi", ([m1, m2, y], "FULL", {}))
    go("targets", ([m1, y], "FULL", {"EVA_TARGETS": '{"2026":[4.6,null,4.3,4.3,4.5,null,4.3]}'}))
    go("clean", ([dirty], "FULL", {"EVA_CLEAN": "auto"}))
    go("clean_force", ([dirty], "FULL", {"EVA_CLEAN": "1", "EVA_CLEAN_KEEP": "14 26", "EVA_CLEAN_HEADER": "3"}))
    go("update", ([m1], "FULL", {}), ([m2], "DATA_ONLY", {}))
    go("update_twice", ([m1], "FULL", {}), ([m2], "DATA_ONLY", {}), ([m2, y], "DATA_ONLY", {}))
    go("update_new_file", ([m2], "DATA_ONLY", {}))
    return outs


def engine_source(ref, workdir):
    """路徑或 git 版本 → 引擎檔路徑；取不到時回傳 None。"""
    if os.path.exists(ref):
        return ref
    src = git_show(ref)
    if src is None:
        return None
    f = Path(workdir) / f"engine_{re.sub(r'[^0-9A-Za-z]', '_', ref)}.py"
    f.write_bytes(src)
    return str(f)


def compare_engines(old, new, workdir):
    """兩版引擎執行同一組情境，回傳 {情境: 差異清單}(只列有差異者)；含處理記錄文字。"""
    work, logs, outs = Path(workdir), {}, {}
    inputs = scenario_inputs(work / "in")
    for tag, engine in (("a", old), ("b", new)):
        d = work / tag

        def run(name, files, out, mode, **env):
            text = run_engine(files, out, mode, engine=engine, **env)
            logs[tag, name] = text.replace(str(d), "<DIR>")
        outs[tag] = scenarios(inputs, d, run)
    bad = {}
    for fa, fb in zip(outs["a"], outs["b"]):
        delta = diff(snapshot(fa), snapshot(fb))
        delta += [f"處理記錄 {n}：{x}" for (t, n) in logs if t == "a" and n.split("#")[0] == fa.stem
                  for x in diff(logs["a", n].splitlines(), logs["b", n].splitlines())]
        if delta:
            bad[fa.stem] = delta
    return bad


if __name__ == "__main__":
    cmd, *args = sys.argv[1:]
    if cmd == "diff":
        found = {"diff": diff(snapshot(args[0]), snapshot(args[1]))}
    elif cmd == "engines":
        os.makedirs(args[2], exist_ok=True)
        found = compare_engines(engine_source(args[0], args[2]), engine_source(args[1], args[2]), args[2])
    else:
        sys.exit(__doc__)
    for name, items in found.items():
        for line in items:
            print(f"[{name}] {line}")
    print("完全相同" if not any(found.values()) else "有差異")
    sys.exit(bool(any(found.values())))
