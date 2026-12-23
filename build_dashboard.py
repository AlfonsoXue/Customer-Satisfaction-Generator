# -*- coding: utf-8 -*-
"""
長榮航空 旅客滿意度互動分析儀表板產生器
EVA Air Passenger Satisfaction Interactive Analysis Dashboard Generator
------------------------------------------------------------------------
讀取問卷原始匯出檔，分析 會員卡別/國籍/搭機年月/班機編號/機型/艙等/起飛城市 等
維度之對應關係，計算「滿意度分數、回覆人數、3分(含)以下原因解析」，
並輸出具備「資料驗證下拉式選單」之互動 Excel 檔，方便同仁快速撈取與洞悉資料。

可重複使用(每月作業)：
  1. 把當月的 DataExport*.xlsx(例：DataExportMAY2026.xlsx)放進
     「滿意度資料庫 ＼ RAW DATA」子資料夾，歷月檔案皆保留於該資料夾。
  2. 直接執行本程式(免帶任何參數)：python build_dashboard.py
     → 自動讀取 RAW DATA 內【全部】DataExport 檔，合併所有年份/月份一起分析，
       將互動 Excel 輸出至「滿意度資料庫」根目錄。
       單月時檔名為該期間(例 …_2026年5月.xlsx)；跨多月時檔名為 …_全期間.xlsx。
     儀表板提供「搭機年度」「搭機月份」下拉選單，可隨時回切到單一月別檢視。
  進階：亦可手動指定單一檔 → python build_dashboard.py 輸入檔.xlsx [輸出檔.xlsx]
"""
import sys, os, glob, re, json, io, base64, contextlib, time, zipfile, zlib, collections, datetime, functools, gc, itertools, types, numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.workbook.defined_name import DefinedName

# ============================ 目標值設定 ============================
# 年度趨勢／目標達成用：服務項目(2026 起新增合併項目) -> 對應之原始構面(可一或多)
#   機場臨櫃報到+登機服務 = 報到櫃檯服務 + 登機服務
#   貴賓室服務            = 貴賓室人員服務 + 貴賓室環境
YEAR_ITEMS = [
    ("機場報到櫃台",          ["報到櫃檯服務"]),
    ("登機服務",              ["登機服務"]),
    ("貴賓室人員服務",        ["貴賓室人員服務"]),
    ("貴賓室環境",            ["貴賓室環境"]),
    ("客艙清潔",              ["客艙清潔"]),
    ("機場臨櫃報到+登機服務",  ["報到櫃檯服務", "登機服務"]),
    ("貴賓室服務",            ["貴賓室人員服務", "貴賓室環境"]),
]
# 各年度目標值，順序同 YEAR_ITEMS；None=不設目標。未列出的年度沿用前一個已列出年度的值(例：2027 沿用 2026)。
# 目標值調整時，直接新增一個年度即可，舊年度的值會保留。
# 免改程式調整單一年度：GUI「目標值設定…」，或環境變數 EVA_TARGETS(見 resolve_targets)。
YEAR_TARGETS = {
    "2024": [4.37, 4.37, 4.37, 4.37, 4.37, None, None],
    "2025": [4.37, 4.37, 4.37, 4.37, 4.37, None, None],
    "2026": [4.49, 4.49, 4.29, 4.29, 4.41, 4.49, 4.29],
}
# 「年度目標達成」頁固定列出的年度；資料中若有其他年度會自動加列
BASE_YEARS = ["2024", "2025", "2026", "2027"]


# 長榮航空尾翼標誌(去背 PNG，取自 eva.ico)，置於各分頁標題列
EVA_TAIL_B64 = (
    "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"
)


def parse_target(value):
    """將單一目標值轉為 float；空白/None 表示不設目標，回傳 None。須為 1~5 之數字，否則丟 ValueError。"""
    text = "" if value is None else str(value).strip()
    if not text:
        return None
    num = float(text)
    if not 1 <= num <= 5:                  # nan 亦會在此擋下
        raise ValueError(f"目標值須介於 1 與 5 之間：{text}")
    return num


def parse_year(value):
    """將年份正規化為 4 位數字串(2000~2099)，否則丟 ValueError。"""
    text = str(value).strip()
    if not re.fullmatch(r"20[0-9]{2}", text):
        raise ValueError(f"年份須為 2000～2099 的 4 位數字：{text}")
    return text


def targets_for(year, table=None):
    """回傳某年度的目標值清單；該年度未列出時沿用前一個已列出年度，更早則全部不設目標。"""
    table = YEAR_TARGETS if table is None else table
    known = [y for y in table if y <= year]
    return list(table[max(known)]) if known else [None] * len(YEAR_ITEMS)


def resolve_targets(raw=None):
    """回傳年度目標值對照表：以 YEAR_TARGETS 為底，再以 raw 覆蓋所列年度(其他年度不變)。
    raw 為 JSON 字串(EVA_TARGETS)，例：{"2027": [4.5, 4.5, 4.3, 4.3, 4.45, 4.5, 4.3]}，順序同 YEAR_ITEMS，null=不設目標。
    格式錯誤時丟 ValueError，不會默默改用預設。"""
    table = dict(YEAR_TARGETS)
    if not raw:
        return table
    try:
        for year, vals in json.loads(raw).items():
            if not isinstance(vals, list) or len(vals) != len(YEAR_ITEMS):
                raise ValueError(f"{year} 年須有 {len(YEAR_ITEMS)} 個目標值")
            table[parse_year(year)] = [parse_target(v) for v in vals]
    except (ValueError, TypeError, AttributeError) as e:
        raise ValueError(f"目標值設定(EVA_TARGETS)格式不正確：{e}")
    return table


# 會員卡別固定排列順序；未列出的卡別依字母接在後面
CARD_ORDER = ["CD", "CG", "CE", "GC", "NIL"]


def order_cards(values):
    """會員卡別依 CARD_ORDER 排列。"""
    return sorted(values, key=lambda v: (CARD_ORDER.index(v) if v in CARD_ORDER else len(CARD_ORDER), v))


# ============================ 進度回報 ============================
class Stopped(BaseException):
    """使用者按下停止。繼承 BaseException，才不會被各處「失敗就改用其他方式」的處理攔下。"""


class Progress:
    """依「各階段資料列數 × 實測每列耗時比重」換算整體進度，供 GUI 顯示百分比與剩餘時間。
    callback(整體比例 0~1, 階段名稱)；未提供 callback(命令列執行)時不做任何事。
    control：介面傳來 "pause"/"resume"/"stop" 的管線；notify(種類, 值)：回報已暫停、正在寫檔。
    暫停與停止只在 check() 生效，且寫檔期間不生效，故不會留下寫到一半的檔案。"""
    # 每列相對耗時(以約 30 萬列實測)：讀來源檔、讀既有匯出檔、建立頁籤/併入資料、儲存
    READ, LOAD, BUILD, SAVE = 1.2, 1.2, 0.55, 0.6

    def __init__(self, callback=None, control=None, notify=lambda kind, value: None):
        self.callback, self.control, self.notify = callback, control, notify
        self.busy_writing, self.checked = False, 0.0
        self.stages, self.base, self.rows, self.count, self.label, self.sent, self.best = [], 0.0, 1, 0, "", 0.0, 0.0

    def plan(self, stages):
        """stages=[(階段名稱, 列數, 每列比重)]，依執行順序。"""
        self.stages = [(n, max(1, r), max(1, r) * w) for n, r, w in stages]
        self.total = sum(u for _n, _r, u in self.stages) or 1

    def check(self):
        """安全點：處理介面的暫停/停止要求；暫停時在此等待。"""
        if self.control is None or self.busy_writing or time.monotonic() - self.checked < 0.05:
            return
        paused = False
        try:
            while paused or self.control.poll():
                want = self.control.recv()
                if want == "stop":
                    raise Stopped
                if paused != (want == "pause"):
                    paused = not paused
                    self.notify("paused", paused)
        except (EOFError, OSError):                       # 介面已關閉
            raise Stopped from None
        self.checked = time.monotonic()

    @contextlib.contextmanager
    def writing(self):
        """此區塊內正在寫入檔案，不可中斷。"""
        self.check()
        self.busy_writing = True
        self.notify("writing", True)
        try:
            yield
        finally:
            self.busy_writing = False
            self.notify("writing", False)

    def stage(self, index):
        """進入第 index 個階段(負數由後往前數)。"""
        self.check()
        if not self.callback:
            return
        index %= len(self.stages)
        self.base = sum(u for _n, _r, u in self.stages[:index])
        self.label, self.rows, self.units = self.stages[index]
        self.count = 0
        self._send()

    def row(self, n=1):
        """目前階段又處理了 n 列。"""
        self.check()
        self.count += n
        if self.callback and self.count % 500 < n and time.monotonic() - self.sent > 0.1:
            self._send()

    def _send(self):
        self.sent = time.monotonic()
        self.best = max(self.best, (self.base + self.units * min(0.99, self.count / self.rows)) / self.total)
        self.callback(self.best, self.label)              # 改走相容模式而重新計數時，進度也不倒退


PROGRESS = Progress()


@contextlib.contextmanager
def report_progress(callback, *control):
    """於此區塊內執行 main() 時回報進度。讀寫 Excel 由 openpyxl 逐列處理且最耗時，故於其逐列函式計數。"""
    global PROGRESS
    from openpyxl.worksheet._reader import WorkSheetParser
    from openpyxl.worksheet._writer import WorksheetWriter
    PROGRESS = progress = Progress(callback, *control)
    parse_row, write_row = WorkSheetParser.parse_row, WorksheetWriter.write_row

    def _parse_row(self, *args, **kwargs):
        progress.row()
        return parse_row(self, *args, **kwargs)

    def _write_row(self, *args, **kwargs):
        progress.row()
        return write_row(self, *args, **kwargs)
    WorkSheetParser.parse_row, WorksheetWriter.write_row = _parse_row, _write_row
    try:
        yield
    finally:
        WorkSheetParser.parse_row, WorksheetWriter.write_row = parse_row, write_row
        PROGRESS = Progress()


def count_rows(path):
    """快速估計活頁簿總列數(只讀各工作表開頭的範圍標記)；讀不到時(如加密檔)以檔案大小估算。"""
    total = 0
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if name.startswith("xl/worksheets/sheet"):
                    with z.open(name) as fh:
                        m = re.search(rb'<dimension ref="[A-Z]+\d+:[A-Z]+(\d+)"', fh.read(4096))
                    total += int(m[1]) if m else 0
    except (OSError, zipfile.BadZipFile, RuntimeError):
        pass
    return total or os.path.getsize(path) // 90


BLANK = "未提供"                        # 篩選欄空白時寫入的文字；留白會比對不到「全部」，使該列從所有統計消失
NOT_IMPORTED = "（尚未匯入）"            # 月份下拉中，還沒有資料的月份加註的文字
NO_REASON = "（無待改善原因）"          # 沒有任何 3 分以下原因時的佔位項目


def filter_text(series):
    """篩選欄轉為乾淨文字：空白 → 未提供；整數不帶 .0(同欄有空白時會被讀成 321.0)。"""
    return by_unique(series, _filter_text)


def _filter_text(series):
    s = series.astype(str).str.replace(r"^(-?\d+)\.0$", r"\1", regex=True)
    return s.where(series.notna() & ~s.str.strip().isin(["", "nan", "None", "NaN", "<NA>"]), BLANK)


def reason_criterion(ref):
    """COUNTIFS 條件：逐字比對 ref 的文字(~ * ? 不當萬用字元，開頭的 > < = 不當運算子)。"""
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({ref},"~","~~"),"*","~*"),"?","~?")'


def top_reason_formula(names, counts):
    """次數最多的原因；都沒有填答時顯示「—」。"""
    return f'=IFERROR(IF(MAX({counts})=0,"—",INDEX({names},MATCH(MAX({counts}),{counts},0))),"—")'


def survey_ids(series):
    """問卷編號轉文字供比對；同欄有空白時會被讀成 1.0，須視同 1。空白 → 空字串。"""
    return series.astype(str).str.replace(r"\.0$", "", regex=True).where(series.notna(), "")


# 匯出檔的旅客欄位(舊版每列皆有；新版只在「基本資料」頁籤)。前者為統計必要欄位
BASICS = ["會員卡別", "國籍", "搭機年度", "搭機月份", "班機編號", "機型", "艙等", "起飛城市", "填答來源", "性別"]
PASSENGER = ["問卷編號", "性別", "會員卡號", "會員卡別", "國籍", "搭機年度", "搭機月份", "搭機日期", "班機編號", "機型", "艙等", "座位號碼",
             "起飛城市", "抵達城市", "關聯航段DEP", "關聯航段ARR", "中文姓名", "英文姓名", "年齡", "填答來源", "填寫日期"]
SUBITEMS = [f"細項{i}{c}" for i in (1, 2) for c in ("題號", "題目", "選項")]


def join_basics(name, base, sat, rsn):
    """新版匯出檔(旅客資料獨立成「基本資料」頁籤)→ 與舊版相同欄位、順序與寫法的 (滿意度, 非滿意度)，以問卷編號合併。
    原因以「非滿意度題號」對應項目(「滿意度題目題號」可能誤植，不採用)；匯出檔有細項、關聯航段欄位時保留，沒有則留空或以起降城市代替。"""
    def tidy(df, title, need, extra=()):
        df = df.rename(columns=lambda c: str(c).strip())
        lack = [c for c in need if c not in df.columns]
        if lack:
            raise RuntimeError(f"檔案「{name}」的『{title}』頁籤缺少欄位：{'、'.join(lack)}。\n　→ 請確認匯出檔沒有修改過標題列。")
        df = df.reindex(columns=[*need, *extra])
        return df[df[need].notna().any(axis=1)].assign(_id=lambda d: survey_ids(d["問卷編號"].map(
            lambda v: v.strip() if isinstance(v, str) else v)))

    def numbers(df, *cols):
        """舊版以數字存放、新版以文字存放的欄位轉為數字；混有其他內容的欄位保留原樣。"""
        for c in cols:
            num = pd.to_numeric(df[c], errors="coerce")
            if num.notna().equals(df[c].notna()):
                df = df.assign(**{c: num})
        return df

    base = tidy(base, "基本資料", ["問卷編號", *BASICS], [c for c in PASSENGER[1:] if c not in BASICS])
    base = base[base["_id"] != ""].drop_duplicates("_id")
    sat = tidy(sat, "滿意度題目", ["問卷編號", "題號", "題目", "分數"])
    rsn = tidy(rsn, "非滿意度題目", ["問卷編號", "非滿意度題號", "題目", "選項"], SUBITEMS)
    if not len(sat):
        raise RuntimeError(f"檔案「{name}」的『滿意度題目』頁籤沒有任何評分。\n"
                           "　→ 請重新匯出，並確認已包含滿意度題目與全部題目後再匯入。")
    print(f"　🔗 「{name}」為新版匯出格式：已用問卷編號合併基本資料（{len(base):,} 份問卷）")
    lost = int((~sat["_id"].isin(base["_id"])).sum()), int((~rsn["_id"].isin(base["_id"])).sum())
    if any(lost):
        print(f"　⚠ 「{name}」有評分 {lost[0]:,} 列、原因 {lost[1]:,} 列的問卷編號不在基本資料中，無法得知班機與月份，已略過。")
    base = numbers(base, "會員卡號", "搭機年度", "搭機月份", "搭機日期")
    base = base.assign(關聯航段DEP=base["起飛城市"].where(base["關聯航段DEP"].isna(), base["關聯航段DEP"]),
                       關聯航段ARR=base["抵達城市"].where(base["關聯航段ARR"].isna(), base["關聯航段ARR"])).drop(columns="問卷編號")
    sat = numbers(sat, "題號")
    sat["分數"] = sat["分數"].where(sat["分數"].isna(), survey_ids(sat["分數"])).astype(object)      # 舊版的分數為文字
    rsn = numbers(rsn.rename(columns={"非滿意度題號": "題號"}), "題號", "細項1題號")
    sat, rsn = (d.assign(_q=pd.to_numeric(d["題號"], errors="coerce")) for d in (sat, rsn))
    rated = sat.drop_duplicates(["_id", "_q"])[["_id", "_q", "分數"]].rename(columns={"分數": "關聯滿意度分數"})
    rsn = numbers(rsn.merge(rated, on=["_id", "_q"], how="left"), "關聯滿意度分數")
    rsn["關聯滿意度題目"] = rsn["_q"].map(sat[sat["題目"].notna()].drop_duplicates("_q").set_index("_q")["題目"])
    return (sat.merge(base, on="_id").reindex(columns=[*PASSENGER, "題號", "題目", "分數"]),
            rsn.merge(base, on="_id").reindex(columns=[*PASSENGER, "題號", "關聯滿意度題目", "關聯滿意度分數", "題目", "選項", *SUBITEMS]))


def _like_formula(value):
    """openpyxl 會當成公式或錯誤值、但在本報表中一定是文字的內容。"""
    return isinstance(value, str) and value[:1] in "=#" and value != ""


def set_text(cell, value):
    """寫入一定是文字的內容(如原因名稱)；= 開頭者不可變成公式。"""
    cell.value = value
    if _like_formula(value):
        cell.data_type = "s"


def append_rows(ws, df):
    """逐列附加明細；= 開頭的文字不可變成公式。"""
    odd = [i for i in range(df.shape[1]) if any(map(_like_formula, df.iloc[:, i].unique()))]
    for row in df.itertuples(index=False):
        ws.append(list(row)); PROGRESS.row()
        for i in odd:
            set_text(ws.cell(row=ws.max_row, column=i + 1), row[i])


def upgrade_formulas(wb):
    """舊檔的原因次數與最主要原因公式改為目前寫法；回傳改了幾格。"""
    n = 0
    for sheet, cols in (("互動查詢", "O"), ("原因解析", "O"), ("清單", "UVWXY")):
        for col in cols if sheet in wb.sheetnames else "":
            for cell in wb[sheet][col]:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    new = re.sub(r"(\$[A-Z]+\$2:\$[A-Z]+\$\d+),(\$[NT]\d+)(?=[,)])", lambda m: f"{m[1]},{reason_criterion(m[2])}", cell.value)
                    n += new != cell.value
                    cell.value = new
    if "問卷項目總覽" in wb.sheetnames:
        for cell in wb["問卷項目總覽"]["H"]:
            m = re.fullmatch(r'=IFERROR\(INDEX\(([^,]+),MATCH\(MAX\(([^,]+)\),\2,0\)\),"—"\)', str(cell.value))
            if m:
                cell.value = top_reason_formula(m[1], m[2]); n += 1
    return n


# ============================ 大型明細快速讀寫 ============================
# 明細動輒數十萬列，openpyxl 逐格建立物件是最大瓶頸；此區塊直接處理工作表 XML，並以「欄 × 不重複值」批次轉換。
# 只處理有把握的格式；任何不符預期(公式、RichText、命名空間前綴、自訂列高/樣式…)一律回傳 None，
# 由呼叫端改走原本的 pandas/openpyxl 路徑，結果相同、只是較慢。
FAST = os.environ.get("EVA_FAST") != "0"                      # EVA_FAST=0：一律走原路徑(供比對/排除問題)
_CELL_RX = re.compile(rb'\s*(?:s="(\d+)"\s*)?(?:t="(\w+)"\s*)?(?:/>|>\s*<(v|is>\s*<t)(?: xml:space="preserve")?(?:\s*/>|>([^<]*)</(?:v|t>\s*</is)>)\s*</c>)')
_PLAIN_RX = re.compile(r"(?![=#])[^\x00-\x1f\ufffe\uffff\ud800-\udfff]*[^\s\x00-\x1f\ufffe\uffff\ud800-\udfff]")


def note_slow(path, what):
    """大型檔案無法走快速路徑時留下記錄，方便解釋為何這次較久。"""
    if FAST and os.path.getsize(path) > 2_000_000:
        print(f"　ℹ 「{what}」含特殊格式，改以相容模式讀取(結果相同，但需時較久)")


def _mixes_bool(values):
    """物件欄中是否有 True/False(與 1/0 視為相等，不可用不重複值合併)。"""
    if values.dtype != object or pd.api.types.infer_dtype(values) in ("string", "integer", "floating"):
        return False                                       # 純文字、純數字：不必逐一檢查
    return any(isinstance(v, (bool, np.bool_)) for v in values)


def by_unique(series, fn):
    """逐元素函式 fn 只對不重複值計算一次再展開；結果等同 fn(series)。"""
    if not FAST or len(series) < 5000 or _mixes_bool(series):
        return fn(series)
    codes, uniq = pd.factorize(series, use_na_sentinel=False)
    res = fn(pd.Series(uniq, dtype=series.dtype)).take(codes)
    res.index = series.index; res.name = series.name
    return res


class NotFast(Exception):
    """此檔不適用快速路徑。"""


def _sheet_parts(z):
    """{工作表名稱: 活頁簿內路徑}"""
    from xml.etree import ElementTree as ET
    rel = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = {}
    for s in ET.fromstring(z.read("xl/workbook.xml")).iter("{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet"):
        t = rel[s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")]
        out[s.get("name")] = t[1:] if t.startswith("/") else "xl/" + t
    return out


class FastSheet:
    """工作表的欄式內容：每欄為 (不重複儲存格原文 list, 每列代碼陣列)。"""

    def __init__(self, z, part, max_rows=None):
        self.wb = z.wb
        if 0 in self.wb._date_formats:                    # 預設樣式就是日期：未標樣式的格子也受影響
            raise NotFast
        if max_rows:                                      # 只看開頭數列(判斷標題列)
            with z.open(part) as fh:
                raw = fh.read(1 << 16)
            a = raw.find(b"<sheetData>") + 11
            ends = [m.end() for m in itertools.islice(re.finditer(b"</row>", raw), max_rows)]
            b = ends[-1] if ends else 0
            if a < 11 or (len(ends) < max_rows and b"</sheetData>" not in raw):
                raise NotFast
        else:
            raw = z.read(part)
            a, b = raw.find(b"<sheetData>") + 11, raw.rfind(b"</sheetData>")
        if a < 11 or b < a:
            raise NotFast
        if not max_rows:
            from xml.etree import ElementTree as ET
            ET.fromstring(raw[:a] + raw[b:])                  # 資料列以外的部分毀損 → 由原路徑回報錯誤
        self.raw, self.a, self.b = raw, a, b
        m = re.search(rb'<dimension ref="A1:([A-Z]+)\d+"', raw[:4096])
        probe = [m[1]] if m else []
        probe += re.findall(rb'<c r="([A-Z]+)\d', raw[a:min(b, a + 200000)])
        from openpyxl.utils import column_index_from_string as ci
        ncol = max([ci(c.decode()) for c in probe] or [0])
        if not 0 < ncol <= 90:                            # re 一個樣式最多 100 組
            raise NotFast
        # 每格一組：r="…" 之後到 </c> 為止的原文(其內容於 values() 以 _CELL_RX 逐一驗證)
        cell = rb'(?:<c r="%s\d++"([^>]*+>(?:\s*+<(?:v|is>\s*+<t)[^>]*+>(?:[^<]*+</(?:v|t>\s*+</is)>)?+\s*+</c>)?+)\s*+)?+'
        rx = rb'<row r="(\d++)"([^>]*+)>\s*+' + b"".join(cell % get_column_letter(i).encode() for i in range(1, ncol + 1)) + rb"</row>"
        if sys.version_info < (3, 11):                    # 3.11 起支援獨占量詞(較快)；舊版改用一般量詞，結果相同
            rx = rx.replace(b"++", b"+").replace(b"*+", b"*").replace(b"?+", b"?")
        rx = re.compile(rx)
        rows = rx.findall(raw, a, b)
        if not rows or len(rows) != raw.count(b"<row", a, b):
            raise NotFast                                  # 有任何一列不符預期 → 不冒險
        cols = list(zip(*rows)); del rows
        rn = np.array(cols[0], dtype="S7").astype("int64")
        if (np.diff(rn) <= 0).any():
            raise NotFast
        if max_rows:                                          # 未寫出的空白列也算在掃描列數內
            k = int((rn <= max_rows).sum())
            rn, cols = rn[:k], [c[:k] for c in cols]
        self.n, self.row_no, self.cols = len(rn), rn, []
        for c in cols[1:]:                                # 第 0 項為列屬性，其後各欄
            PROGRESS.check()
            uniq = list(dict.fromkeys(c)); at = {u: i for i, u in enumerate(uniq)}
            self.cols.append((uniq, np.fromiter(map(at.__getitem__, c), dtype=np.int32, count=len(c))))
        self.attrs = self.cols.pop(0)

    def values(self, uniq):
        """儲存格原文 → 與 openpyxl(data_only) 相同的 Python 值。"""
        out = []
        for u in uniq:
            if not u:
                out.append(None); continue
            m = _CELL_RX.fullmatch(u)
            if not m:
                raise NotFast
            style, typ, tag, v = m.groups()
            if v is None or v == b"":
                out.append("" if typ in (b"inlineStr", b"str") and v is not None else None); continue
            if typ == b"s":
                out.append(self.wb.worksheets[0]._shared_strings[int(v)])
            elif typ in (b"inlineStr", b"str"):
                if (typ == b"inlineStr") == (tag == b"v") or b"\r" in v or b"_x" in v:
                    raise NotFast
                s = v.decode("utf-8")
                if "&" in s:
                    from xml.etree import ElementTree as ET
                    s = ET.fromstring(f"<t>{s}</t>").text
                out.append(s)
            elif typ in (None, b"n") and tag == b"v":
                s = v.decode()
                num = float(s) if re.search("[.eE]", s) else int(s)
                if style and int(style) in self.wb._date_formats:
                    from openpyxl.utils.datetime import from_excel
                    num = from_excel(num, self.wb.epoch, timedelta=int(style) in self.wb._timedelta_formats)
                out.append(num)
            else:
                raise NotFast
        return out

    def frame_like_read_excel(self, header, **na):
        """等同 pd.read_excel(engine="openpyxl", header=header)；型別推斷只看不重複值，再依代碼展開。"""
        from pandas.io.parsers import TextParser
        n_all = int(self.row_no[-1])
        cols, last = [], 0
        for uniq, codes in self.cols:
            vals = []
            for v in self.values(uniq):
                if v is None:
                    v = ""
                elif isinstance(v, float) and v == int(v):
                    v = int(v)
                vals.append(v)
            if n_all != self.n:                            # 略過未寫出的空白列
                full = np.full(n_all, len(vals)); full[self.row_no - 1] = codes
                vals.append(""); codes = full
            blank = np.array([v == "" for v in vals], dtype=bool)
            hit = np.flatnonzero(~blank[codes])
            if len(hit):
                last = max(last, int(hit[-1]) + 1)
            cols.append((vals, codes, len(hit) > 0))
        while cols and not cols[-1][2]:
            cols.pop()
        if not cols:
            raise NotFast
        if header is None:
            names, start = list(range(len(cols))), 0
        else:
            if last <= header:
                raise NotFast
            head = [vals[codes[header]] for vals, codes, _h in cols]
            if len(head) < 2:
                raise NotFast
            names, start = list(TextParser([head, [0] * len(head)], header=0).read().columns), header + 1
        out = {}
        for i, (vals, codes, _h) in enumerate(cols):
            PROGRESS.check()
            codes = codes[start:last]
            sub, uq = pd.factorize(codes)                  # 標題列的文字不可影響該欄型別
            ser = TextParser([[vals[k], 0] for k in uq], header=None, **na).read()[0] if len(uq) else pd.Series([], dtype=object)
            out[i] = ser.take(sub).array
        df = pd.DataFrame(out); df.columns = names
        return df

    def frame_raw(self):
        """等同以 openpyxl 逐列取值後 pd.DataFrame(rows, columns=標題)。"""
        if int(self.row_no[0]) != 1 or int(self.row_no[-1]) != self.n:
            raise NotFast
        if not any(uniq[codes[-1]] for uniq, codes in self.cols):
            raise NotFast                                  # 資料下方只有列高等設定的空列，不可算成資料
        out, names = {}, []
        for i, (uniq, codes) in enumerate(self.cols):
            vals = self.values(uniq)
            names.append(vals[codes[0]])
            sub, uq = pd.factorize(codes[1:])
            out[i] = pd.DataFrame([(vals[k],) for k in uq])[0].take(sub).array if len(uq) else []
        df = pd.DataFrame(out); df.columns = names
        return df


    def replace(self, col, mask, texts):
        """把第 col 欄中 mask(不含標題列)為 True 的儲存格改為 texts 的文字，樣式不變。"""
        uniq, codes = list(self.cols[col][0]), self.cols[col][1].copy()
        new = {}
        for i, text in zip(np.flatnonzero(mask) + 1, texts):
            key = (codes[i], text)
            if key not in new:
                m = _CELL_RX.fullmatch(uniq[codes[i]]) if uniq[codes[i]] else None
                style = b' s="%s"' % m[1] if m and m[1] else b""
                safe = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").encode("utf-8")
                new[key] = len(uniq)
                uniq.append(style + b' t="inlineStr"><is><t>' + safe + b"</t></is></c>")
            codes[i] = new[key]
        self.cols[col] = (uniq, codes)
        self.own = False                                   # 內容已改 → 由欄片段重新組合


@functools.lru_cache(maxsize=1)
def _open_zip(path, _stamp):
    """整檔讀入記憶體；並以 openpyxl 開啟一次(唯讀，不讀資料列)：取得共用字串與日期樣式，毀損的檔案也在此現形。"""
    from openpyxl import load_workbook
    with open(path, "rb") as fh:
        data = fh.read()
    z = zipfile.ZipFile(io.BytesIO(data))
    z.wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    return z


def fast_read_excel(path, sheet_name, header=0, nrows=None, **na):
    """pd.read_excel 的快速版(na=空值判定參數)；不適用時回傳 None。"""
    if not FAST or not path.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        z = _open_zip(path, os.path.getmtime(path))
        df = FastSheet(z, _sheet_parts(z)[sheet_name], nrows).frame_like_read_excel(header, **na)
        PROGRESS.row(len(df))
        return df
    except MemoryError:                                   # 原路徑需要更多記憶體，不必再試
        raise
    except Exception:                                     # 快速路徑的任何問題都不影響產製：改走原路徑
        return None


def _cell_tail(value, ws, style=0, loaded=False, text=False):
    """一個值寫成儲存格 XML 時，r="…" 之後的部分(與 openpyxl 輸出逐字相同)。
    loaded=True：值來自既有檔案，文字一律視為文字(不因 = 開頭變公式)；沒有值也沒有樣式者不寫出，回傳 None。"""
    st = f' s="{style}"' if style else ""
    if type(value) is int and abs(value) < 10 ** 15:        # 更長的整數由 openpyxl 決定有效位數
        return f'"{st} t="n"><v>{value}</v></c>'
    if type(value) is str and len(value) < 32767 and _PLAIN_RX.fullmatch(value) and not value[0].isspace():
        s = value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        return f'"{st} t="inlineStr"><is><t>{s}</t></is></c>'
    if loaded and value is None:
        return f'"{st} t="n" />' if style else None
    from openpyxl.cell._writer import etree_write_cell       # 公式、錯誤值、NaN、前後空白等 → 由 openpyxl 決定
    from xml.etree import ElementTree as ET
    got = []
    from openpyxl.cell import Cell
    c = Cell(ws, 1, 1)                                       # 不加入工作表，僅借用其樣式表(日期格式需登記)
    if (loaded or text) and type(value) is str:              # text=True：= 開頭仍是文字
        c._value, c.data_type = value, "s"
    else:
        c.value = value
    etree_write_cell(types.SimpleNamespace(write=got.append), ws, c, styled=not loaded and c.has_style)
    return '"' + st + ET.tostring(got[0], encoding="unicode").split('r="A1"', 1)[1]


def frame_cells(df, ws, text=False):
    """DataFrame → [(各不重複值的儲存格 XML, 每列代碼)]，供 rows_xml 使用。"""
    cols = []
    for j in range(len(df.columns)):
        PROGRESS.check()
        s = df.iloc[:, j]
        arr = s.to_numpy(dtype=object) if s.dtype.kind not in "iu" else s.to_numpy()
        if _mixes_bool(arr):
            keys = pd.Series([None if v is None or v != v else (type(v).__name__, v) for v in arr], dtype=object)
            codes, uniq = pd.factorize(keys); uniq = [k[1] for k in uniq]
        else:
            codes, uniq = pd.factorize(arr)
        tails = [_cell_tail(v.item() if isinstance(v, np.generic) else v, ws, text=text) for v in uniq]
        if (codes < 0).any():
            tails.append(_cell_tail(arr[int(np.argmax(codes < 0))], ws))           # 代碼 -1 → 末項
        cols.append((tails, codes))
    return cols


def rows_xml(cols, n, first_row, row_attrs=None, chunk=16384):
    """逐批產生 n 列資料的 XML(bytes)。row_attrs=(各不重複列屬性文字, 每列代碼)。"""
    letters = [get_column_letter(j + 1) for j in range(len(cols))]
    arrs = [(None if None in tails else np.array(tails, dtype=object), tails, codes) for tails, codes in cols]
    step = 3 * len(cols) + 2
    for lo in range(0, n, chunk):
        hi = min(n, lo + chunk)
        nums = [str(r) for r in range(first_row + lo, first_row + hi)]
        parts = [""] * (step * (hi - lo))
        if row_attrs is None:
            parts[0::step] = [f'<row r="{r}">' for r in nums]
        else:
            parts[0::step] = [f'<row r="{r}"{row_attrs[0][k]}>' for r, k in zip(nums, row_attrs[1][lo:hi].tolist())]
        for j, (frag, tails, codes) in enumerate(arrs):
            if frag is not None:
                parts[1 + 3 * j::step] = [f'<c r="{letters[j]}'] * (hi - lo)
                parts[2 + 3 * j::step] = nums
                parts[3 + 3 * j::step] = frag[codes[lo:hi]].tolist()
            else:                                          # 該欄有些列不寫出儲存格
                parts[1 + 3 * j::step] = [f'<c r="{letters[j]}{r}{tails[k]}' if tails[k] is not None else ""
                                          for r, k in zip(nums, codes[lo:hi].tolist())]
        parts[step - 1::step] = ["</row>"] * (hi - lo)
        yield "".join(parts).encode("utf-8")


class _ParallelDeflate:
    """以多執行緒分段壓縮(zlib 會釋放 GIL)，輸出仍是單一標準 deflate 串流。"""

    def __init__(self, pool, level):
        self.pool, self.level, self.jobs, self.buf = pool, level, collections.deque(), []
        self.size = 0

    def _job(self, data):
        c = zlib.compressobj(self.level, zlib.DEFLATED, -15)
        return c.compress(data) + c.flush(zlib.Z_SYNC_FLUSH)

    def compress(self, data):
        self.jobs.append(self.pool.submit(self._job, bytes(data)))
        out = []
        while self.jobs and (self.jobs[0].done() or len(self.jobs) > 8):
            out.append(self.jobs.popleft().result())
        return b"".join(out)

    def flush(self):
        out = [j.result() for j in self.jobs]
        self.jobs.clear()
        return b"".join(out) + zlib.compressobj(self.level, zlib.DEFLATED, -15).flush()


def save_book(wb, path, big=None):
    """等同 wb.save(path)，但先在記憶體完成再寫檔：中途失敗(如記憶體不足)時不會毀掉原有檔案。
    big={分頁名稱: (列數含標題, 產生資料列 XML 的迭代器)} 的分頁只有標題列在記憶體，其餘直接寫出。"""
    from concurrent.futures import ThreadPoolExecutor
    from openpyxl.writer.excel import ExcelWriter
    from openpyxl.worksheet._writer import WorksheetWriter
    big = big or {}

    class Writer(ExcelWriter):
        def write_worksheet(self, ws):
            if ws.title not in big:
                return super().write_worksheet(ws)
            from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
            ws._drawing = SpreadsheetDrawing(); ws._drawing.charts, ws._drawing.images = ws._charts, ws._images
            writer = WorksheetWriter(ws); writer.write()
            ws._rels = writer._rels
            with open(writer.out, "rb") as fh:
                xml = fh.read()
            writer.cleanup()
            last, chunks = big[ws.title]
            head, tail = xml.split(b"</sheetData>")
            head = re.sub(rb'(<dimension ref="A1:[A-Z]+)\d+"', rb'\g<1>%d"' % last, head, count=1)
            info = zipfile.ZipInfo(ws.path[1:], time.localtime()[:6]); info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            with self._archive.open(info, "w", force_zip64=last > 500_000) as fh:
                if hasattr(fh, "_compressor"):
                    fh._compressor = _ParallelDeflate(pool, 6)
                fh.write(head)
                for part in chunks:
                    fh.write(part)
                    PROGRESS.row(part.count(b"<row ") if PROGRESS.callback else 0)
                fh.write(b"</sheetData>" + tail)
            self.manifest.append(ws)

    done = io.BytesIO()
    with ThreadPoolExecutor(min(4, os.cpu_count() or 1)) as pool, \
            zipfile.ZipFile(done, "w", zipfile.ZIP_DEFLATED, allowZip64=True, compresslevel=6) as z:
        wb.properties.modified = datetime.datetime.now(tz=datetime.timezone.utc).replace(tzinfo=None)
        Writer(wb, z).save()
    with PROGRESS.writing(), open(path, "wb") as fh:
        fh.write(done.getbuffer())


def _loaded_cells(fs, ws, check=False):
    """既有明細 → rows_xml 所需的欄片段與列屬性；樣式編號於儲存當下才向活頁簿登記(與 openpyxl 逐格寫出時相同)。"""
    from openpyxl.worksheet.dimensions import RowDimension
    if fs.own:
        return None                                        # 原樣沿用，不需重組
    ids = ws.parent._cell_styles
    cols = []
    for uniq, codes in fs.cols:
        sub, used = pd.factorize(codes[1:])                    # 標題列獨有的內容不必處理
        uniq, codes, tails = [uniq[k] for k in used], sub, []
        for u, v in zip(uniq, fs.values(uniq)):
            m = _CELL_RX.fullmatch(u) if u else None
            tails.append(_cell_tail(v, ws, (int(m[1]) if check else ids.add(ids[int(m[1])])) if m and m[1] else 0, True))
        cols.append((tails, codes))
    attrs, (row_codes, used) = [], pd.factorize(fs.attrs[1][1:])
    for a in (fs.attrs[0][k] for k in used):
        d = {k: v for k, v in re.findall(r'([\w:]+)="([^"]*)"', a.decode()) if ":" not in k and k != "spans"}
        if "s" in d:
            raise NotFast
        attrs.append("".join(f' {k}="{v}"' for k, v in dict(RowDimension(ws, **d)).items()) if d else "")
    return cols, fs.n - 1, 2, (attrs, row_codes)


def _old_rows(fs, first, ws=None):
    """既有資料列的 XML：本程式寫出者原樣沿用，經 Excel 存檔者由欄片段重新組合。"""
    if not fs.own:
        yield from rows_xml(*_loaded_cells(fs, ws))
        return
    raw = re.sub(rb'<c r="[A-Z]+\d+" t="(?:n|inlineStr)"(?: />|><v ?/></c>)', b"", fs.raw[first:fs.b])
    for i in range(0, len(raw), 1 << 23):
        yield raw[i:i + (1 << 23)]


def fast_load(path, names):
    """載入既有匯出檔，但 names 兩張明細只載入標題列；回傳 (活頁簿, {名稱: (DataFrame, 產生既有資料列 XML 的函式)})，不適用時 None。"""
    if not FAST or not path.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        from openpyxl import load_workbook
        z = _open_zip(path, os.path.getmtime(path)); _open_zip.cache_clear()
        parts = _sheet_parts(z)
        out, stub = {}, {}
        for n in names:
            raw = z.read(parts[n])
            stub[parts[n]] = raw[:raw.index(b"</row>") + 6] + raw[raw.rindex(b"</sheetData>"):]
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as w:
            for i in z.infolist():
                w.writestr(i.filename, stub[i.filename] if i.filename in stub else z.read(i))
        wb = load_workbook(buf)
        if any(wb[n].max_row > 1 for n in names):          # 資料列上有註解/超連結等附加物件 → 完整載入以保留
            raise NotFast
        for n in names:
            fs = FastSheet(z, parts[n])
            first = fs.raw.find(b"</row>", fs.a) + 6
            df = fs.frame_raw()
            fs.own = (all(not a for a in fs.attrs[0][1:]) and len(fs.attrs[0]) <= 2 and     # 本程式寫出且未經其他軟體存檔
                      not any(re.match(rb' s="| t="s"|(?! t=)', u) for uq, cd in fs.cols
                              for u in (uq[k] for k in pd.unique(cd[1:])) if u))
            out[n] = (df, functools.partial(_old_rows, fs, first))
            PROGRESS.row(len(df))
        for n in names:                                    # 先轉換一次片段，有不支援的內容就在此改走原路徑
            out[n][1].keywords["ws"] = wb[n]
            _loaded_cells(out[n][1].args[0], wb[n], check=True)
        return wb, out
    except MemoryError:
        raise
    except Exception:                                     # 同上：改以 openpyxl 完整載入
        PROGRESS.count = 0
        return None


def save_frames(path, frames):
    """{分頁名稱: DataFrame} 存成 Excel，內容與 DataFrame.to_excel(index=False) 相同。"""
    def special(v):                                        # 日期、無限大等由 pandas 決定格式
        return isinstance(v, (datetime.date, datetime.time, datetime.timedelta)) or isinstance(v, float) and np.isinf(v)
    big = {}
    if FAST and not any(special(v) for df in frames.values() for i in range(df.shape[1]) for v in df.iloc[:, i].unique()):
        big = {n: df.astype(object).where(df.notna(), "") for n, df in frames.items() if len(df)}
    direct = contextlib.nullcontext() if big else PROGRESS.writing()
    with direct, pd.ExcelWriter(io.BytesIO() if big else path, engine="openpyxl") as w:
        for n, df in frames.items():
            (df.iloc[:0] if n in big else df).to_excel(w, sheet_name=n, index=False)
        if big:
            save_book(w.book, path, {n: (len(df) + 1, rows_xml(frame_cells(df, w.sheets[n]), len(df), 2)) for n, df in big.items()})


def main():
    """建立/更新儀表板的主流程(可被 GUI 以 in-process 方式重複呼叫)。
    執行行為由環境變數控制：EVA_DB_ROOT(資料庫根)、EVA_OUTPUT_FILE(匯出檔)、
    EVA_UPDATE_MODE(FULL/DATA_ONLY)、EVA_REBUILD(=1 強制全重建)。"""

    # ============================ 路徑設定 ============================
    # 資料庫根目錄。原始匯出檔放在其下的「RAW DATA」子資料夾(檔名 DataExportMMMYYYY.xlsx，
    # 例：DataExportMAY2026.xlsx)；互動分析成品則輸出到根目錄本身。
    # 如需暫時改用其他資料夾，可設定環境變數 EVA_DB_ROOT 覆蓋(免改程式)。
    _NET_ROOT = r"\\omdfile\omd\PMS\17.WS服務檢討會-顧客滿意度與OCSS\01 全球滿意度彙整\01 顧客滿意度統計\滿意度資料庫"
    _DB_ROOT   = os.environ.get("EVA_DB_ROOT") or _NET_ROOT
    INPUT_DIR  = os.path.join(_DB_ROOT, "RAW DATA")   # 原始匯出檔(DataExport*.xlsx)所在子資料夾
    OUTPUT_DIR = _DB_ROOT                              # 互動分析成品輸出位置(根目錄)

    def _resolve_inputs(arg):
        """決定要分析的輸入檔(可多檔)：
           (0) 環境變數 EVA_INPUT_FILES 明確指定(以系統路徑分隔)→ 直接採用該些檔(GUI 自選檔案，免資料夾)。
           (1) 命令列有給 → 只分析該檔(完整路徑直接用；只給檔名則接到 INPUT_DIR)。
           (2) 未給 → 抓 INPUT_DIR 內【全部】DataExport*.xlsx，合併所有年份/月份一起分析。"""
        env_files = os.environ.get("EVA_INPUT_FILES")
        if env_files:
            files = [p for p in env_files.split(os.pathsep) if p.strip()]
            _miss = [p for p in files if not os.path.exists(p)]
            if _miss:
                raise FileNotFoundError("找不到指定的輸入檔：" + "; ".join(_miss))
            if files:
                return files
        if arg:
            return [arg if os.path.dirname(arg) else os.path.join(INPUT_DIR, arg)]
        cands = sorted(glob.glob(os.path.join(INPUT_DIR, "DataExport*.xlsx")))
        if not cands:
            raise FileNotFoundError(
                f"在 {INPUT_DIR} 找不到 DataExport*.xlsx，請確認匯出檔已放入 RAW DATA 子資料夾，"
                f"或於命令列指定輸入檔：python build_dashboard.py 完整檔名.xlsx")
        return cands

    # ============================ 更新行為開關 (可自行切換) ============================
    # 當「成品檔已存在」且未加 --rebuild 時，重跑本程式的行為由 UPDATE_MODE 決定：
    #   "DATA_ONLY" → 僅刷新『滿意度明細』『原因明細』兩張明細，並同步更新標題之資料期間、『清單』類別欄與
    #                 各分頁下拉選單範圍；其餘分析頁之人工維護(備註、目標值編修等)一律保留。
    #   "FULL"      → 以最新資料【重建所有頁籤】(等同全新建檔)；目標值取 EVA_TARGETS 或程式預設，
    #                 不保留 Excel 內對分析頁的人工編輯。
    # 亦可用環境變數覆蓋(免改程式)：EVA_UPDATE_MODE=DATA_ONLY 或 FULL。
    UPDATE_MODE = (os.environ.get("EVA_UPDATE_MODE") or "FULL").strip().upper().replace(" ", "_")
    if UPDATE_MODE not in ("DATA_ONLY", "FULL"):
        print(f"　⚠ UPDATE_MODE 設定值『{UPDATE_MODE}』無效，已改用預設 FULL(重建所有頁籤)。")
        UPDATE_MODE = "FULL"

    # ---- 模式旗標：--rebuild 或環境變數 EVA_REBUILD=1 → 強制完整重建所有分頁(等同 FULL) ----
    _REBUILD = bool(os.environ.get("EVA_REBUILD"))
    if "--rebuild" in sys.argv:
        _REBUILD = True
        sys.argv = [a for a in sys.argv if a != "--rebuild"]

    INPUT_FILES = _resolve_inputs(sys.argv[1] if len(sys.argv) > 1 else None)
    print(f"共偵測到 {len(INPUT_FILES)} 個輸入檔：")
    for _f in INPUT_FILES:
        print("   -", os.path.basename(_f))
    # OUTPUT_FILE 於下方取得資料期間後再決定，輸出至 OUTPUT_DIR(資料庫根目錄)。

    # ============================ 1. 讀取與整理資料 ============================
    SAT_SHEET = "滿意度題目(Satisfaction Question)"
    RSN_SHEET = "非滿意度題目(Non Satisfaction Questio"

    # ---- 資料清理模式(整合自 survey_cleaner)：EVA_CLEAN = auto / 1(force) / 0(off) ----
    #   auto  ：逐檔自動偵測——僅當有 CONFIDENTIAL 浮水印或標題不在第 1 列時才清理；
    #           已清理乾淨(或偵測不到需清理之處)者直接讀取產製。
    #   force ：一律以第 CLEAN_HEADER1 列為標題清理。
    #   off   ：完全不清理，直接讀取。
    #   清理動作：以標題列為準、移除無標題空白欄、只保留指定題號(預設 14/16/17/18/26)；
    #   找不到「題號」欄的工作表(如非滿意度表)原樣保留。題號/分數維持原數值型別。
    _clean_raw = str(os.environ.get("EVA_CLEAN", "")).strip().lower()
    if _clean_raw == "auto":
        CLEAN_MODE = "auto"
    elif _clean_raw in ("1", "true", "on", "yes", "force"):
        CLEAN_MODE = "force"
    else:
        CLEAN_MODE = "off"
    CLEAN_KEEP = {p for p in re.split(r"[,\s、，;；]+", (os.environ.get("EVA_CLEAN_KEEP") or "14 16 17 18 26").strip()) if p} or {"14", "16", "17", "18", "26"}
    CLEAN_QCOL = (os.environ.get("EVA_CLEAN_QCOL") or "題號").strip()
    try:
        CLEAN_HEADER1 = int(os.environ.get("EVA_CLEAN_HEADER") or 3)
        CLEAN_HEADER = max(0, CLEAN_HEADER1 - 1)
    except ValueError:
        CLEAN_HEADER1, CLEAN_HEADER = 3, 2
    CLEAN_SUBITEMS = str(os.environ.get("EVA_CLEAN_SUBITEMS", "")).strip().lower() in ("1", "true", "on", "yes")
    # 清理後另存乾淨檔：預設存到網路資料夾，檔名依資料月份自動命名為「全球顧客滿意度 (MMMYYYY)_cleaned.xlsx」
    CLEAN_SAVE = str(os.environ.get("EVA_CLEAN_SAVE", "1")).strip().lower() in ("1", "true", "on", "yes")
    CLEAN_SAVE_DIR = (os.environ.get("EVA_CLEAN_SAVE_DIR") or os.path.join(_NET_ROOT, "RAW DATA")).strip()
    _MON3 = dict(enumerate("JAN FEB MAR APR MAY JUN JUL AUG SEP OCT NOV DEC".split(), 1))
    # 自動偵測標題列用的「已知欄名」(出現足夠多即視為標題列)
    _KNOWN_HEADERS = {"問卷編號", "會員卡別", "國籍", "搭機年度", "搭機月份", "班機編號",
                      "機型", "艙等", "起飛城市", "填答來源", "性別", "構面", "服務項目",
                      "題號", "分數", "關聯滿意度分數", "選項", "滿意度題目題號", "非滿意度題號", CLEAN_QCOL}

    def _find_qcol(df, qcol):
        target = str(qcol).strip()
        for c in df.columns:
            if str(c).strip() == target:
                return c
        return None

    def _clean_df(df):
        """清理單一工作表：去除標題前後空白、移除無標題空白欄、依題號保留指定題目。
        無題號欄的工作表(如非滿意度表)原樣保留(僅去空白欄)。題號/分數等維持原數值型別。"""
        df = df.copy()
        df.columns = [str(c).strip() for c in df.columns]
        df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
        col = _find_qcol(df, CLEAN_QCOL)
        if col is None:
            return df
        qn = df[col].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)  # 16.0→16，保留 16.1
        if CLEAN_SUBITEMS:
            qn = qn.str.split(".").str[0]                                          # 含子題：16.1→16
        return df[qn.isin(CLEAN_KEEP)].copy()

    def _period_tag(d1):
        """由清理後的滿意度資料推導 MMMYYYY(如 APR2026)；無法判定回傳 UNKNOWN。"""
        try:
            yr = pd.to_numeric(d1.get("搭機年度"), errors="coerce").dropna()
            mo = pd.to_numeric(d1.get("搭機月份"), errors="coerce").dropna()
            if len(yr) and len(mo):
                y = int(yr.mode().iloc[0]); m = int(mo.mode().iloc[0])
                return f"{_MON3.get(m, str(m))}{y}"
        except Exception:
            pass
        return "UNKNOWN"

    def _save_cleaned(d1, d2):
        """將清理後的兩個工作表另存為乾淨 DataExport 檔到 CLEAN_SAVE_DIR。
        檔名：全球顧客滿意度 (MMMYYYY)_cleaned.xlsx。回傳路徑或 None(未啟用/失敗)。"""
        if not CLEAN_SAVE:
            return
        fname = f"全球顧客滿意度 ({_period_tag(d1)})_cleaned.xlsx"
        try:
            os.makedirs(CLEAN_SAVE_DIR, exist_ok=True)
        except Exception as e:
            print(f"　⚠ 無法建立/存取清理檔資料夾，略過另存：{CLEAN_SAVE_DIR}（{e}）")
            return
        out = os.path.join(CLEAN_SAVE_DIR, fname)
        try:
            save_frames(out, {SAT_SHEET[:31]: d1, RSN_SHEET[:31]: d2})
            print(f"　💾 已另存清理檔：{out}")
        except Exception as e:
            print(f"　⚠ 清理檔另存失敗(不影響儀表板產製)：{out}（{e}）")

    # ---- 受保護/加密檔案自動解鎖：密碼解密(優先 msoffcrypto)或 Excel COM 解除 IRM/權限 ----
    FILE_PASSWORD = os.environ.get("EVA_FILE_PASSWORD") or ""   # 開啟密碼(常為人事代號)，由 GUI 帶入
    _xl = {"app": None}

    def _make_excel():
        """建立 Excel.Application COM 物件，能容忍 gen_py 快取毀損。
        先試早期繫結(EnsureDispatch)；若快取毀損(如 CLSIDToClassMap 錯誤)則清快取重試，
        仍失敗則改用純動態晚期繫結(dynamic.Dispatch)，完全不依賴 gen_py 快取。"""
        import win32com.client as win32           # 需 Windows + Excel + pywin32
        try:
            return win32.gencache.EnsureDispatch("Excel.Application")
        except Exception:
            pass
        # 清除毀損的 gen_py 快取後再試一次早期繫結
        try:
            import win32com as _w32, shutil
            gp = getattr(_w32, "__gen_path__", None)
            if gp:
                shutil.rmtree(gp, ignore_errors=True)
            # 移除已載入的 gen_py 模組參照，迫使重建
            for _mod in [m for m in list(sys.modules) if "win32com.gen_py" in m]:
                sys.modules.pop(_mod, None)
        except Exception:
            pass
        try:
            import importlib
            import win32com.client as win32b
            importlib.reload(win32b.gencache)
            return win32b.gencache.EnsureDispatch("Excel.Application")
        except Exception:
            pass
        # 最後手段：純動態晚期繫結(不使用 gen_py)
        import win32com.client.dynamic as _dyn
        return _dyn.Dispatch("Excel.Application")

    def _get_excel():
        if _xl["app"] is None:
            app = _make_excel()
            app.Visible = False
            app.DisplayAlerts = False
            for _attr, _val in (("AskToUpdateLinks", False), ("EnableEvents", False),
                                ("ScreenUpdating", False)):
                try:
                    setattr(app, _attr, _val)               # 盡量抑制各種互動式提示視窗
                except Exception:
                    pass
            _xl["app"] = app
        return _xl["app"]

    def _quit_excel():
        app = _xl.get("app")
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
            _xl["app"] = None

    def _excel_com_unprotect(src_path, password=None):
        """以背景 Excel 開啟受保護檔，解除 IRM/權限後另存乾淨 .xlsx 暫存檔。
        關鍵：一律帶入 Password 參數(沒有真密碼就帶佔位字串)，使受密碼保護的檔案
        會丟出可攔截的錯誤，而非跳出 Excel 的輸入密碼視窗。"""
        import tempfile
        nm = os.path.basename(src_path)
        try:
            excel = _get_excel()
        except Exception as e:
            raise RuntimeError(
                f"需透過 Excel 解鎖，但本機無法啟動 Excel COM（需 Windows + 已安裝 Excel + pywin32）。原因：{e}")
        tmp = tempfile.mktemp(suffix=".xlsx", prefix="eva_unlocked_")
        # 沒有真密碼時帶入一個不可能正確的佔位密碼 → Excel 不會跳視窗，而是回報錯誤讓我們攔截
        open_pw = password if password else "__eva_no_password__"
        try:
            # 位置參數：Open(FileName, UpdateLinks=0, ReadOnly=True, Format=None, Password)
            # 一律帶 Password(第5個)，使受密碼保護的檔不會跳出輸入密碼視窗；在早/晚期繫結皆可用
            wb = excel.Workbooks.Open(os.path.abspath(src_path), 0, True, None, open_pw)
        except Exception as e:
            if password:
                raise RuntimeError(
                    f"以 Excel 開啟「{nm}」失敗：密碼(人事代號)可能不正確"
                    f"（注意大小寫與前置 0）。原因：{e}")
            raise RuntimeError(
                f"檔案「{nm}」受密碼保護，需要密碼才能開啟。\n"
                f"　→ 請在『清理設定…』的「檔案密碼」輸入此檔密碼(通常為人事代號)後重試；"
                f"程式會背景自動帶入，不會跳出 Excel 密碼視窗。")
        try:
            wb.Permission.Enabled = False           # 解除 IRM 權限保護(若有)
        except Exception:
            pass
        wb.SaveAs(os.path.abspath(tmp), 51)         # 位置參數：FileFormat=51 (.xlsx)
        wb.Close(False)                             # 位置參數：SaveChanges=False
        return tmp

    def _is_encrypted(p):
        """判斷檔案是否為『密碼加密』的 Office 檔。回傳 True/False；無法判斷時回傳 None。"""
        # 1) msoffcrypto(若有)最準
        try:
            import msoffcrypto
            with open(p, "rb") as fh:
                return bool(msoffcrypto.OfficeFile(fh).is_encrypted())
        except ImportError:
            pass
        except Exception:
            pass
        # 2) 後援：掃描 OLE2 內是否含加密串流名(UTF-16LE)；掃整個檔以免大檔漏判
        try:
            with open(p, "rb") as fh:
                blob = fh.read()
            return (("EncryptedPackage".encode("utf-16-le") in blob) or
                    ("EncryptionInfo".encode("utf-16-le") in blob))
        except Exception:
            return None

    def _decrypt_with_password(src_path, password):
        """用開啟密碼解密受保護檔，另存乾淨 .xlsx 暫存檔並回傳路徑。
        優先用純 Python 的 msoffcrypto(免 Excel)；輸出非有效 xlsx 或未安裝時，改用 Excel COM 帶密碼開啟。"""
        import tempfile
        name = os.path.basename(src_path)
        try:
            import msoffcrypto
        except ImportError:
            msoffcrypto = None
        if msoffcrypto is not None:
            tmp = tempfile.mktemp(suffix=".xlsx", prefix="eva_dec_")
            decrypted = False
            try:
                with open(src_path, "rb") as fin:
                    off = msoffcrypto.OfficeFile(fin)
                    off.load_key(password=password)
                    with open(tmp, "wb") as fout:
                        off.decrypt(fout)
                decrypted = True
            except Exception as e:
                try:
                    os.remove(tmp)
                except Exception:
                    pass
                _m = str(e).lower()
                if any(k in _m for k in ("password", "key", "incorrect", "verifier")):
                    raise RuntimeError(
                        f"檔案「{name}」解鎖失敗：密碼(人事代號)不正確，請確認後重試"
                        f"（注意大小寫與前置 0）。")
                # 其他原因(可能非密碼加密/格式特殊)→ 落到 Excel COM 後援
            if decrypted:
                if zipfile.is_zipfile(tmp):
                    return tmp                      # 解密成功且為有效 xlsx
                try:
                    os.remove(tmp)
                except Exception:
                    pass
                # 解密「成功」但內容非有效 xlsx：多半是密碼不符(部分加密法不報錯)或舊格式
                # → 改用 Excel COM 帶密碼開啟(較相容)，若仍失敗會丟出清楚訊息
        return _excel_com_unprotect(src_path, password=password)

    def _resolve_readable(path):
        """回傳 (可讀路徑, 是否為暫存檔)：原檔可直接讀就用原檔；若受保護/毀損/為 OLE2 外殼，
        則自動以密碼解鎖或 Excel 重新另存乾淨 xlsx。"""
        name = os.path.basename(path)
        try:
            sz = os.path.getsize(path)
        except Exception:
            sz = -1
        try:
            with open(path, "rb") as fh:
                head = fh.read(8)
        except OSError as e:
            raise RuntimeError(f"無法開啟檔案「{name}」：{e}")

        is_zip = head[:4] == b"PK\x03\x04"                               # 真正的 .xlsx/.xlsm(ZIP)
        is_ole2 = head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"        # OLE2(舊式 .xls 或受保護的 xlsx 外殼)
        _t = head.lstrip().lower()
        is_html = _t.startswith(b"<") or _t.startswith(b"<?xml") or _t.startswith(b"<!doctype")

        try:
            import msoffcrypto  # noqa
            _has_mso = True
        except Exception:
            _has_mso = False
        _kind = ("ZIP/xlsx" if is_zip else "OLE2(加密或舊xls)" if is_ole2
                 else "HTML/XML" if is_html else "其他/未知")
        print(f"　🔍 檔案診斷「{name}」：前綴={head[:4].hex(' ')} 大小={sz} bytes "
              f"類型={_kind} msoffcrypto={'有' if _has_mso else '無'} "
              f"已輸入密碼={'是' if FILE_PASSWORD else '否'}")

        if is_zip:
            # 開頭是 PK，但仍須確認是『完整』ZIP；毀損/特殊壓縮 → 嘗試以 Excel 救援
            if zipfile.is_zipfile(path):
                return path, False
            print(f"　⚠ 「{name}」開頭為 ZIP 但結構不完整(可能毀損或特殊壓縮)，"
                  f"嘗試以背景 Excel 重新另存為乾淨 xlsx…")
            tmp = _excel_com_unprotect(path, password=(FILE_PASSWORD or None))
            print(f"　　✓ 已重新另存(暫存檔)，讀取中…")
            return tmp, True
        if is_ole2:
            # (a) 先試是否為可直接讀取的舊式 .xls
            try:
                pd.ExcelFile(path, engine="xlrd").sheet_names
                return path, False
            except Exception:
                pass
            # (b) 有提供開啟密碼(人事代號)→ 以密碼解鎖(背景帶入，不跳視窗)
            if FILE_PASSWORD:
                print(f"　🔓 「{name}」受密碼保護，使用所輸入之密碼(人事代號)背景解鎖…")
                tmp = _decrypt_with_password(path, FILE_PASSWORD)
                print(f"　　✓ 已解鎖(暫存檔)，讀取中…")
                return tmp, True
            # (c) 沒給密碼：先判斷是否為『密碼加密』。是 → 直接擋下並提示(避免 Excel 跳出輸入密碼視窗)
            if _is_encrypted(path):
                raise RuntimeError(
                    f"檔案「{name}」受密碼保護，但尚未提供密碼。\n"
                    f"　→ 請在『清理設定…』的「檔案密碼」輸入此檔密碼(通常為人事代號)後再產生；"
                    f"程式會背景自動帶入解鎖，不會跳出 Excel 的密碼視窗。")
            # (d) 非密碼加密(視為 IRM/權限保護)→ 以 Excel COM 自動解除
            print(f"　🔓 「{name}」疑似受權限/IRM 保護，改用背景 Excel 自動解除保護後讀取…")
            tmp = _excel_com_unprotect(path)
            print(f"　　✓ 已解除保護(暫存檔)，讀取中…")
            return tmp, True
        if is_html:
            raise RuntimeError(
                f"檔案「{name}」其實是 HTML 表格（副檔名雖為 Excel），無法區分"
                f"『{SAT_SHEET}』與『{RSN_SHEET}』兩個工作表。\n"
                f"　→ 請在 Excel 開啟後另存為真正的 .xlsx（需含上述兩個工作表）再匯入。")
        # 其他/未知：嘗試以 Excel 開啟另存(說不定可救)，否則明確擋下
        try:
            print(f"　🔓 「{name}」格式未知，嘗試以背景 Excel 開啟並另存為 xlsx…")
            tmp = _excel_com_unprotect(path)
            return tmp, True
        except RuntimeError:
            raise RuntimeError(
                f"無法讀取檔案「{name}」（非有效 Excel/可能毀損），且無法以 Excel 自動解除。\n"
                f"　→ 請確認為有效的 .xlsx；必要時在 Excel 重新另存後再匯入。")

    def _eng(rp):
        return "openpyxl" if rp.lower().endswith((".xlsx", ".xlsm")) else None

    # 文字 NA 在國籍欄是納米比亞的代碼，不可當成空值；其他欄位維持視為空值
    from pandas._libs.parsers import STR_NA_VALUES
    _NA_ARGS = {"keep_default_na": False, "na_values": sorted(STR_NA_VALUES - {"NA"})}

    def _read_sheet(rp, src_name, sheet_name, header=0):
        df = _read_raw(rp, src_name, sheet_name, header)
        for c in df.columns:
            if str(c).strip() != "國籍" and df[c].dtype.kind not in "iufbM":
                na = df[c] == "NA"
                if na.any():
                    df[c] = df[c].mask(na)
        return df

    def _read_raw(rp, src_name, sheet_name, header):
        _fast = fast_read_excel(rp, sheet_name, header, **_NA_ARGS)
        if _fast is not None:
            return _fast
        try:
            _slow = pd.read_excel(rp, sheet_name=sheet_name, engine=_eng(rp), header=header, **_NA_ARGS)
            note_slow(rp, sheet_name)
            return _slow
        except ValueError as e:
            if "not found" in str(e).lower() or "worksheet" in str(e).lower():
                try:
                    avail = "、".join(pd.ExcelFile(rp, engine=_eng(rp)).sheet_names)
                except Exception:
                    avail = "(無法列出)"
                raise RuntimeError(
                    f"檔案「{src_name}」中找不到工作表『{sheet_name}』。\n"
                    f"　該檔實際工作表：{avail}\n"
                    f"　→ 請確認匯出的是正確的 DataExport 檔（需同時含滿意度／非滿意度兩個工作表）。")
            raise
        except Exception as e:
            _m = str(e).lower()
            if "not a zip" in _m or e.__class__.__name__ == "BadZipFile":
                _hint = ("已提供密碼但仍無法讀取，請確認密碼(人事代號)正確"
                         if FILE_PASSWORD else
                         "若此檔受密碼保護，請在『清理設定…』輸入正確的人事代號當密碼")
                raise RuntimeError(
                    f"檔案「{src_name}」不是有效的 .xlsx（ZIP）。\n"
                    f"　常見原因：(1) 受密碼保護但密碼不符；(2) 檔案毀損；(3) 為『假 Excel』/HTML/舊式 .xls。\n"
                    f"　→ {_hint}；否則請在 Excel 另存為 .xlsx 後再匯入。")
            raise

    def _detect_sheet(rp, sheet_name, max_scan=15):
        """掃描某工作表前 max_scan 列(不設標題)，回傳 (標題列 0-based 索引 或 None, 是否有 CONFIDENTIAL 浮水印)。
        標題列判定：該列包含『題號欄名』，或包含 >=3 個已知欄名。"""
        try:
            raw = fast_read_excel(rp, sheet_name, None, nrows=max_scan)
            if raw is None:
                raw = pd.read_excel(rp, sheet_name=sheet_name, header=None,
                                    nrows=max_scan, engine=_eng(rp))
        except Exception:
            return None, False
        header_row, watermark = None, False
        for i in range(len(raw)):
            vals = [str(v).strip() for v in raw.iloc[i].tolist() if pd.notna(v)]
            if any("confidential" in v.lower() for v in vals):
                watermark = True
            sval = set(vals)
            if header_row is None and (CLEAN_QCOL in sval or len(sval & _KNOWN_HEADERS) >= 3):
                header_row = i
        return header_row, watermark

    def _basics_sheet(rp):
        """新版匯出檔的旅客資料頁籤名稱；舊版沒有此頁籤，回傳 None。"""
        try:
            return next((n for n in _sheet_parts(_open_zip(rp, os.path.getmtime(rp))) if "基本資料" in n), None)
        except Exception:                                 # 非 xlsx 或毀損：由後續讀取回報
            return None

    def _auto_plan(rp, name):
        """自動判定某檔是否需要清理，以及兩個工作表的標題列。
        回傳 (need_clean, hdr_sat, hdr_rsn)。"""
        hr1, wm1 = _detect_sheet(rp, SAT_SHEET)
        hr2, wm2 = _detect_sheet(rp, RSN_SHEET)
        watermark = wm1 or wm2
        sat_off = (hr1 is not None and hr1 >= 1)     # 標題不在第 1 列
        rsn_off = (hr2 is not None and hr2 >= 1)
        need = bool(watermark or sat_off or rsn_off)
        hdr1 = hr1 if (hr1 is not None) else 0
        hdr2 = hr2 if (hr2 is not None) else 0
        _why = []
        if watermark:
            _why.append("偵測到 CONFIDENTIAL 浮水印")
        if sat_off or rsn_off:
            _why.append(f"標題不在第 1 列(滿意度第 {hdr1+1} 列、非滿意度第 {hdr2+1} 列)")
        if need:
            print(f"　🔎 「{name}」自動判定：需要清理（{'；'.join(_why)}）")
        else:
            print(f"　🔎 「{name}」自動判定：已是乾淨格式(標題在第 1 列、無浮水印)，直接讀取產製，不清理")
        return need, hdr1, hdr2

    # 逐檔解析→(必要時自動解保護)→讀取兩個工作表→(視模式清理)；最後關閉背景 Excel
    if CLEAN_MODE == "auto":
        print(f"　🧹 清理模式：自動偵測（僅在有浮水印或標題不在第 1 列時清理；保留題號 {'/'.join(sorted(CLEAN_KEEP))}）")
    elif CLEAN_MODE == "force":
        print(f"　🧹 清理模式：一律清理（標題第 {CLEAN_HEADER1} 列、保留題號 {'/'.join(sorted(CLEAN_KEEP))}、{'含' if CLEAN_SUBITEMS else '不含'}子題）")
    # ---- 規劃進度：各階段的預估資料列數 ----
    _n_in = [count_rows(_f) for _f in INPUT_FILES]
    _stages = [(f"讀取資料檔（{i}/{len(_n_in)}）", n, Progress.READ) for i, n in enumerate(_n_in, 1)]
    _out_env = os.environ.get("EVA_OUTPUT_FILE")
    _n_old = 0
    if UPDATE_MODE == "DATA_ONLY" and not _REBUILD and _out_env and os.path.exists(_out_env):
        _n_old = count_rows(_out_env)
        _stages.append(("讀取既有匯出檔", _n_old, Progress.LOAD))
    _n_all = _n_old + sum(_n_in)
    PROGRESS.plan(_stages + [("併入新資料" if _n_old else "建立分析頁籤", _n_all, Progress.BUILD),
                             ("儲存 Excel 檔", _n_all, Progress.SAVE)])

    _frames1, _frames2 = [], []
    try:
        for _fi, _f in enumerate(INPUT_FILES):
            PROGRESS.stage(_fi)
            _name = os.path.basename(_f)
            _rp, _is_tmp = _resolve_readable(_f)
            try:
                # 決定本檔是否清理、及兩工作表標題列
                if CLEAN_MODE == "auto":
                    _do_clean, _hdr1, _hdr2 = _auto_plan(_rp, _name)
                elif CLEAN_MODE == "force":
                    _do_clean, _hdr1, _hdr2 = True, CLEAN_HEADER, CLEAN_HEADER
                else:
                    _do_clean, _hdr1, _hdr2 = False, 0, 0
                _base = _basics_sheet(_rp)
                if _base:                          # 新版格式：各頁籤標題列一律自動判定
                    _hdr0, _hdr1, _hdr2 = (_detect_sheet(_rp, _s)[0] or 0 for _s in (_base, SAT_SHEET, RSN_SHEET))
                _d1 = _read_sheet(_rp, _name, SAT_SHEET, header=_hdr1)
                _d2 = _read_sheet(_rp, _name, RSN_SHEET, header=_hdr2)
                if _base and "搭機年度" not in [str(_c).strip() for _c in _d1.columns]:
                    _d1, _d2 = join_basics(_name, _read_sheet(_rp, _name, _base, header=_hdr0), _d1, _d2)
                if _do_clean:
                    _b1, _b2 = len(_d1), len(_d2)
                    _d1, _d2 = _clean_df(_d1), _clean_df(_d2)
                    print(f"　🧹 {_name}：滿意度 {_b1:,}→{len(_d1):,} 列、非滿意度 {_b2:,}→{len(_d2):,} 列")
                    _save_cleaned(_d1, _d2)        # 清理後另存乾淨檔到指定資料夾
                _frames1.append(_d1)
                _frames2.append(_d2)
            finally:
                if _is_tmp:
                    try:
                        os.remove(_rp)
                    except Exception:
                        pass
    finally:
        _quit_excel()

    df1 = pd.concat(_frames1, ignore_index=True)
    df2 = pd.concat(_frames2, ignore_index=True)
    print(f"合併後：滿意度題目 {len(df1):,} 列、非滿意度題目 {len(df2):,} 列")

    # 構面(題號 -> 友善中文名稱)
    QNUM_TO_NAME = {14: "報到櫃檯服務", 16: "貴賓室人員服務", 17: "貴賓室環境",
                    18: "登機服務", 26: "客艙清潔"}
    DIM_ORDER = ["報到櫃檯服務", "貴賓室人員服務", "貴賓室環境", "登機服務", "客艙清潔"]

    # 各年度目標值：預設見檔案開頭 YEAR_TARGETS，GUI/EVA_TARGETS 可覆蓋指定年度；成品中亦可再編修
    _target_table = resolve_targets(os.environ.get("EVA_TARGETS"))
    _data_years = set(pd.to_numeric(df1["搭機年度"], errors="coerce").dropna().astype(int).astype(str))
    YEAR_ROWS = sorted(set(BASE_YEARS) | set(_target_table) | _data_years)
    # 「當年度」＝資料中最新的年度(年度篩選選「全部」時以此年度的目標值著色)
    _CUR_YEAR = max(_data_years) if _data_years else YEAR_ROWS[-1]
    MIN_N = 5   # 回覆人數 <= MIN_N 不列計滿意度平均(但回覆人數仍顯示)

    # ---- 「年度目標達成」頁版面列位(提前計算，供所有頁籤引用第三點『目標值』儲存格著色) ----
    #   各頁分數儲存格之漸層著色一律參照此頁第三點「目標值」之當年度該列，改一處、全簿色彩連動。
    YSHEET = "年度目標達成"
    _Y_SC_HR, _Y_SC_R0 = 5, 6                                              # 平均分數
    _Y_CN_HR, _Y_CN_R0 = _Y_SC_R0 + len(YEAR_ROWS) + 2, _Y_SC_R0 + len(YEAR_ROWS) + 3   # 回覆人數
    _Y_TG_HR, _Y_TG_R0 = _Y_CN_R0 + len(YEAR_ROWS) + 2, _Y_CN_R0 + len(YEAR_ROWS) + 3   # 目標值(第三點)
    _Y_TG_CUR_ROW = _Y_TG_R0 + YEAR_ROWS.index(_CUR_YEAR)                  # 當年度目標值該列
    ITEM_TGT_COL = {}        # 構面/項目 → 在第三點之欄字母(供互動查詢依年度動態取目標)
    for _j, (_nm, _cs) in enumerate(YEAR_ITEMS):
        _key = _cs[0] if len(_cs) == 1 else _nm
        ITEM_TGT_COL[_key] = get_column_letter(3 + _j)

    # 區域(依起飛城市歸併)。順序：東北亞、東南亞、歐洲/澳洲、北美、台灣、中國/香港/澳門
    REGION_ORDER = ["東北亞", "東南亞", "歐洲/澳洲", "北美", "台灣", "中國/香港/澳門"]
    _REGION_CITIES = {
        "台灣":          ["TPE", "TSA", "KHH"],
        "東北亞":        ["NRT", "HND", "KIX", "CTS", "FUK", "OKA", "SDJ", "KMQ", "AOJ",
                         "UKB", "MYJ", "ICN", "GMP", "PUS"],                       # 日本+韓國
        "東南亞":        ["BKK", "CNX", "HAN", "SGN", "DAD", "SIN", "KUL", "MNL",
                         "CEB", "CRK", "CGK", "DPS", "KTI", "DEL"],                # 含柬埔寨金邊(KTI)、印度德里(DEL)
        "歐洲/澳洲":     ["AMS", "CDG", "LHR", "MUC", "MXP", "VIE", "BNE"],         # 歐洲+澳洲(布里斯本)
        "北美":          ["LAX", "SFO", "SEA", "YVR", "ORD", "IAH", "JFK", "DFW", "IAD", "YYZ"],
        "中國/香港/澳門": ["CAN", "PEK", "PVG", "SHA", "SZX", "XMN", "HGH", "TFU", "CTU",   # 中國大陸
                         "HKG", "MFM"],                                            # 香港、澳門
    }
    CITY_TO_REGION = {c: reg for reg, cs in _REGION_CITIES.items() for c in cs}

    # 艙等(代碼 -> 友善標籤)
    CABIN_MAP = {"C": "商務艙(C)", "K": "豪華經濟艙(K)", "Y": "經濟艙(Y)"}

    _qnum = pd.to_numeric(df1["題號"], errors="coerce")
    _is_sub = _qnum.notna() & (_qnum % 1 != 0)
    if CLEAN_SUBITEMS:
        _qnum = _qnum // 1                             # 子題 16.1 視為 16
    df1["構面"] = _qnum.map(QNUM_TO_NAME)
    df1["艙等"] = df1["艙等"].map(CABIN_MAP).fillna(df1["艙等"])

    # 題目英文 -> 題號 -> 構面(供非滿意度表對應)
    _q = pd.DataFrame({"題目": df1["題目"], "題號": _qnum})
    _q = _q[_q["題目"].notna()]                        # 空白題目無從對應，其原因維持「其他」
    text_to_qnum = _q.drop_duplicates("題號").set_index("題目")["題號"].to_dict()
    for _t, _n in _q.drop_duplicates().itertuples(index=False):
        text_to_qnum.setdefault(_t, _n)                # 各月題目文字可能不同，每種文字都要認得
    df2["構面"] = df2["關聯滿意度題目"].map(text_to_qnum).map(QNUM_TO_NAME)
    # 對應不到 5 大構面之原因(其關聯題目非保留題號，如 Wi-Fi/餐飲等機上題項)構面會是空值；
    # 填為「其他」使其在「全部」檢視仍可計數(選特定構面時自動排除)，避免待改善原因 TOP 提及次數歸零。
    _n_face_na = int(df2["構面"].isna().sum())
    df2["構面"] = df2["構面"].fillna("其他").replace(r"^\s*$", "其他", regex=True)
    if _n_face_na:
        print(f"　ℹ 原因明細：{_n_face_na:,} 列關聯題目非 5 大項目，項目歸為「其他」(於『全部』檢視仍計入待改善原因次數)")
    df2["艙等"] = df2["艙等"].map(CABIN_MAP).fillna(df2["艙等"])

    # ---- 年度/月份正規化：避免被讀成浮點(2025.0)後 astype(int) 崩潰 ----
    def _to_int_str(series, _direct=False):
        """將年度/月份等欄位正規化為乾淨整數字串：2025.0 / '2025.0' / 2025 → '2025'。
        無法轉為數值者保留原字串(僅去除結尾 .0)。"""
        if len(series) >= 5000 and not _direct and FAST:
            return by_unique(series, lambda u: _to_int_str(u, True))
        s = series.astype(str).str.replace(r"\.0+$", "", regex=True)
        num = pd.to_numeric(series, errors="coerce")
        mask = num.notna()
        if mask.any():
            s = s.copy()
            s.loc[mask] = num[mask].round().astype("int64").astype(str)
        return s

    def _numkey(x):
        """排序鍵：能轉數值就以數值排序，否則以字串排序，永不崩潰。"""
        try:
            return (0, float(x))
        except Exception:
            return (1, str(x))

    # 整理後的明細資料表
    # ---- 年度別統計規則：2025 年僅計入「填答來源為 EDM 連結」之旅客；2026(含)以後維持全部 ----
    #   各年度資料命名可能有差異(2026=「EDM」、2025=「EMD連結」等)，故同時比對多個關鍵字。
    EDM_ONLY_YEARS = {y for y in re.split(r"[,\s、，;；]+", (os.environ.get("EVA_EDM_ONLY_YEARS") or "2025").strip()) if y}
    EDM_SOURCE_KWS = [k for k in re.split(r"[,\s、，;；/|]+", (os.environ.get("EVA_EDM_SOURCE") or "EDM EMD").strip()) if k]
    if not EDM_SOURCE_KWS:
        EDM_SOURCE_KWS = ["EDM", "EMD"]
    _EDM_PAT = "|".join(re.escape(k) for k in EDM_SOURCE_KWS)
    _EDM_LABEL = "/".join(EDM_SOURCE_KWS)

    def _apply_year_source_rule(df, label=""):
        """指定年度(EDM_ONLY_YEARS)僅保留『填答來源含任一 EDM 關鍵字(EDM/EMD…)』之列；其餘年度全部保留。"""
        yr = df["搭機年度"].astype(str).str.strip()
        src = df["填答來源"].astype(str)
        tgt = yr.isin(EDM_ONLY_YEARS)
        is_edm = src.str.contains(_EDM_PAT, case=False, na=False, regex=True)
        # 診斷：列出各目標年度的『填答來源』分布與套規則後保留列數(歸零時警告)
        if tgt.any():
            for y in sorted(set(yr[tgt])):
                m = tgt & (yr == y)
                dist = src[m].value_counts().to_dict()
                kept = int((m & is_edm).sum())
                print(f"　🎯 {y} 年（{label}）EDM 規則：原始來源分布 {dist}；含「{_EDM_LABEL}」保留 {kept} 列")
                if kept == 0 and int(m.sum()) > 0:
                    print(f"　⚠ {y} 年（{label}）套用 EDM 規則後為 0 列！請確認該年度『填答來源』實際字樣；"
                          f"若非 {_EDM_LABEL}，可設定環境變數 EVA_EDM_SOURCE=實際字樣(多個以空白/逗號分隔)。")
        keep = (~tgt) | (tgt & is_edm)
        _drop = int((~keep).sum())
        if _drop:
            print(f"　🎯 年度統計規則：{'/'.join(sorted(EDM_ONLY_YEARS))} 年僅計入填答來源含「{_EDM_LABEL}」者，"
                  f"{label}排除 {_drop:,} 列")
        return df[keep].copy()

    sat = df1[["問卷編號", "會員卡別", "國籍", "搭機年度", "搭機月份", "班機編號",
               "機型", "艙等", "起飛城市", "填答來源", "性別", "構面", "分數"]].copy()
    # 所有「下拉篩選用」維度欄一律轉文字，確保 COUNTIFS 文字比對與萬用字元(*)正常運作
    _FILTER_COLS = ["會員卡別", "國籍", "班機編號", "機型", "艙等", "起飛城市", "填答來源", "性別", "搭機年度"]
    if CLEAN_SUBITEMS and _is_sub.any():                  # 同一問卷同時有 16 與 16.1 時以 16 為準
        _k = pd.MultiIndex.from_frame(sat[["問卷編號", "構面", "搭機年度", "搭機月份", "起飛城市"]].astype(str))
        _main = ~_is_sub & pd.to_numeric(sat["分數"], errors="coerce").notna()
        sat = sat[~(_is_sub & _k.isin(_k[_main]))].copy()
    sat["搭機年度"] = _to_int_str(sat["搭機年度"])
    sat["搭機月份"] = _to_int_str(sat["搭機月份"])
    for c in _FILTER_COLS:
        sat[c] = filter_text(sat[c])
    _other = int(sat["構面"].isna().sum())
    if _other:
        print(f"　ℹ 滿意度有 {_other:,} 列題號不屬於 5 大項目，不列入明細與統計")
        sat = sat[sat["構面"].notna()]
    sat = _apply_year_source_rule(sat, "滿意度")          # 2025 僅計入 EDM 連結填答
    if not pd.to_numeric(sat["分數"], errors="coerce").notna().any():
        raise RuntimeError("來源檔中沒有任何可列入統計的評分，無法產製。\n"
                           "　→ 請確認題號、分數欄有資料，以及 2025 年是否只有非 EDM 問卷(依規則不計入)。")
    try:
        _yc = sat["搭機年度"].astype(str).value_counts().to_dict()
        print(f"　📅 各年度滿意度列數：{ {k: int(v) for k, v in sorted(_yc.items())} }")
    except Exception:
        pass
    # 依起飛城市歸併「區域」(置於最末欄，不影響既有欄序)；未列入對照者歸「其他」
    sat["區域"] = sat["起飛城市"].astype(str).map(CITY_TO_REGION).fillna("其他")
    _unmapped = sorted(set(sat.loc[sat["區域"] == "其他", "起飛城市"]) - {BLANK})
    if _unmapped:
        print(f"※ 注意：下列起飛城市尚未列入區域對照，暫歸『其他』，請於 _REGION_CITIES 補上：{_unmapped}")

    # ---- 由資料自動判定「資料期間」範圍(可跨多年月)，供檔名與標題動態使用 ----

    def period_labels(df):
        """由明細資料推導資料期間文字，回傳 (中文, 中文緊湊, 英文, 月別數)。"""
        per = df[["搭機年度", "搭機月份"]].drop_duplicates().copy()
        per["_y"] = pd.to_numeric(per["搭機年度"], errors="coerce").fillna(0).astype(int)
        per["_m"] = pd.to_numeric(per["搭機月份"], errors="coerce").fillna(0).astype(int)
        for c in ("_y", "_m"):
            if (per[c] > 0).any():
                per = per[per[c] > 0]                 # 略過年度、月份空白的列
        per = per.sort_values(["_y", "_m"])
        first, last, n = per.iloc[0], per.iloc[-1], len(per)
        tw = lambda r: f"{r['搭機年度']} 年 {r['搭機月份']} 月"
        tight = lambda r: f"{r['搭機年度']}年{r['搭機月份']}月"
        en = lambda r: f"{_MON3.get(r['_m'], r['搭機月份'])} {r['搭機年度']}"
        if n == 1:
            return tw(last), tight(last), en(last), n
        return (f"{tw(first)} ～ {tw(last)}（共 {n} 個月別）", f"{tight(first)}～{tight(last)}",
                f"{en(first)} – {en(last)}", n)

    PERIOD_TW, PERIOD_TW_TIGHT, PERIOD_EN, N_PERIODS = period_labels(sat)

    def overview_rows(sdf, n_reasons, n_surveys, period_tw):
        """「使用說明」資料概況之各列(標題, 內容)；FULL 建立與 DATA_ONLY 更新共用。"""
        def kinds(col):
            return sdf[col][sdf[col] != BLANK].nunique()
        return [
            ("資料期間", period_tw),
            ("問卷回覆份數", f"{n_surveys:,} 份"),
            ("評分紀錄筆數", f"{len(sdf):,} 筆"),
            ("3分以下原因填答", f"{n_reasons:,} 筆"),
            ("涵蓋服務項目", "報到櫃檯、貴賓室人員、貴賓室環境、登機服務、客艙清潔(共5項)"),
            ("涵蓋起飛城市", f"{kinds('起飛城市')} 個航站（歸併為 {sdf['區域'].nunique()} 大區域）"),
            ("涵蓋班機編號", f"{kinds('班機編號')} 個班次"),
            ("涵蓋旅客國籍", f"{kinds('國籍')} 國"),
        ]

    OUTPUT_NAME = "EVA_旅客滿意度互動分析_全期間.xlsx" if N_PERIODS > 1 else f"EVA_旅客滿意度互動分析_{PERIOD_TW_TIGHT}.xlsx"
    # 匯出路徑優先序：環境變數 EVA_OUTPUT_FILE(GUI 用) > 命令列第 2 參數 > 預設(資料庫根目錄 / 自動檔名)
    OUTPUT_FILE = (os.environ.get("EVA_OUTPUT_FILE")
                   or (sys.argv[2] if len(sys.argv) > 2 else os.path.join(OUTPUT_DIR, OUTPUT_NAME)))

    rsn = df2[["問卷編號", "會員卡別", "國籍", "班機編號", "機型", "艙等", "起飛城市",
               "填答來源", "性別", "構面", "關聯滿意度分數", "選項", "細項1選項",
               "搭機年度", "搭機月份"]].copy()
    rsn.columns = ["問卷編號", "會員卡別", "國籍", "班機編號", "機型", "艙等", "起飛城市",
                   "填答來源", "性別", "構面", "關聯分數", "原因選項", "細項", "搭機年度", "搭機月份"]
    rsn["搭機年度"] = _to_int_str(rsn["搭機年度"])
    rsn["搭機月份"] = _to_int_str(rsn["搭機月份"])
    for c in _FILTER_COLS:
        rsn[c] = filter_text(rsn[c])
    rsn["區域"] = rsn["起飛城市"].astype(str).map(CITY_TO_REGION).fillna("其他")  # 末欄
    # 「待改善原因」欄：優先採用較具體之「細項」，細項為空白/無文字時改用「原因選項」；
    # 供原因清單(REASON_LIST)與各原因次數分析(TOP10／原因解析／問卷項目總覽最主要原因)統一使用。
    _xi_empty = rsn["細項"].isna() | rsn["細項"].astype(str).str.strip().isin(["", "nan", "None", "NaN", "-"])
    rsn["待改善原因"] = rsn["原因選項"].where(_xi_empty, rsn["細項"]).astype(str).str.strip()
    rsn = _apply_year_source_rule(rsn, "原因")            # 2025 僅計入 EDM 連結填答

    sat["構面"] = sat["構面"].astype(str)
    rsn["原因選項"] = rsn["原因選項"].astype(str)

    # 搭機月份改存為「數值」(1..12)：月份篩選一律走「介於 起月～迄月」之數值範圍(單月即 [n,n])，
    # 數值比較才正確(文字配 ">=" 會被當數值致比對落空)。期間顯示已於此前算好，不受影響。
    for _df in (sat, rsn):
        _df["搭機月份"] = pd.to_numeric(_df["搭機月份"], errors="coerce").fillna(0).astype(int)
    _no_month = int((sat["搭機月份"] == 0).sum())
    if _no_month:
        print(f"　⚠ 滿意度有 {_no_month:,} 列沒有搭機月份，無法歸入任何月份，不列入統計(請檢查來源檔)。")

    # 分數一律轉為「數值」：部分年度來源檔可能把分數存成文字(如 2025)，
    # 而 Excel 的 SUMIFS/AVERAGEIFS 只加總數值、會略過文字 → 導致平均顯示 0。
    # 故在寫入明細前強制數值化，確保各年度分數統計一致正確。
    sat["分數"] = pd.to_numeric(sat["分數"], errors="coerce")
    rsn["關聯分數"] = pd.to_numeric(rsn["關聯分數"], errors="coerce")
    _bad = int(sat["分數"].isna().sum())
    if _bad:
        print(f"　⚠ 滿意度分數有 {_bad:,} 列空白或非數值，已略過、不列入統計(請檢查來源檔分數欄)。")
        sat = sat[sat["分數"].notna()]                 # 留下會算進回覆人數，使平均偏低

    # 去除重複明細列：每份問卷(問卷編號)在同一(年/月/城市)對同一構面只計一次，
    # 使「回覆數量＝不重複問卷份數(份)」。可移除重複匯出/多列(多航段等)造成之灌水；
    # 因題號→構面為 1:1，同問卷同構面分數相同，移除重複列後平均不變。
    _bs, _br = len(sat), len(rsn)
    _SAT_DEDUP_KEYS = ["問卷編號", "構面", "搭機年度", "搭機月份", "起飛城市"]
    sat = sat.drop_duplicates(subset=_SAT_DEDUP_KEYS).reset_index(drop=True)
    rsn = rsn.drop_duplicates().reset_index(drop=True)
    if (_bs - len(sat)) or (_br - len(rsn)):
        print(f"　已忽略重複明細：滿意度 {_bs - len(sat)} 列(以問卷編號×項目×年×月×城市為準)、原因 {_br - len(rsn)} 列")

    n_sat, n_rsn = len(sat), len(rsn)
    # 公式範圍上界固定為 Excel 最大列(1048576)，使各分頁公式「與資料列數無關」：
    # 日後只更新明細資料(不重建儀表板)時，列數增減公式仍正確涵蓋。Excel 對 COUNTIFS/
    # AVERAGEIFS/SUMIFS 之整欄範圍會自動只算到「已使用範圍」，效能不受影響。
    FORMULA_MAX_ROW = 1048576
    sat_lo, sat_hi = 2, FORMULA_MAX_ROW
    rsn_lo, rsn_hi = 2, FORMULA_MAX_ROW
    print(f"滿意度明細 {n_sat} 列；原因明細 {n_rsn} 列")

    # 各維度選項清單(含「全部」)
    def opts(series, manual_order=None):
        vals = manual_order if manual_order else sorted(series.dropna().astype(str).unique())
        return ["全部"] + list(vals)

    def build_lists(sdf, rdf):
        """由明細資料(sdf/rdf)推導各維度下拉清單與原因清單；可用於全新或累積後資料。"""
        sdf = {c: pd.Series(sdf[c].dropna().unique()) for c in sdf.columns}      # 以下只需要不重複值
        L = {
            "構面": opts(sdf["構面"], DIM_ORDER),
            "會員卡別": opts(sdf["會員卡別"], order_cards(sdf["會員卡別"].dropna().astype(str).unique())),
            "艙等": opts(sdf["艙等"], sorted(sdf["艙等"].astype(str).unique(), key=lambda v: (
                [*CABIN_MAP.values(), v].index(v), v))),
            "機型": opts(sdf["機型"]),
            "起飛城市": opts(sdf["起飛城市"]),
            "區域": opts(sdf["區域"], [r for r in REGION_ORDER if r in set(sdf["區域"])]
                         + (["其他"] if (sdf["區域"] == "其他").any() else [])),
            "國籍": opts(sdf["國籍"]),
            "班機編號": opts(sdf["班機編號"]),
            "填答來源": opts(sdf["填答來源"]),
            "性別": opts(sdf["性別"]),
            "搭機年度": opts(sdf["搭機年度"], sorted(sdf["搭機年度"].dropna().unique(), key=_numkey)),
            "搭機月份": opts(sdf["搭機月份"], sorted(sdf["搭機月份"].dropna().unique(), key=_numkey)),
        }
        R = {}
        for x in sorted(rdf["待改善原因"].dropna().astype(str).str.strip().unique()):
            if x not in ("", "nan", "None", NO_REASON):
                R.setdefault(x.lower(), x)                 # COUNTIFS 不分大小寫，只差大小寫者視為同一原因
        return L, sorted(R.values()) or [NO_REASON]

    LISTS, REASON_LIST = build_lists(sat, rsn)

    # ============================ 2. 樣式定義 (EVA 品牌) ============================
    FN = "Microsoft JhengHei"
    EVA_GREEN   = "004D33"   # 主色 深綠
    EVA_MID     = "00875A"   # 次級綠
    EVA_LIGHT   = "E3F0EB"   # 淺綠底
    EVA_LIGHT2  = "F2F8F5"   # 更淺綠底(隔行)
    EVA_GOLD    = "B7903B"   # 金
    EVA_ORANGE  = "D9534F"   # 警示/低分(沉穩紅)
    WHITE, BLACK, GREY, LGREY = "FFFFFF", "1A1A1A", "595959", "D9D9D9"
    INPUT_FILL  = "FFF7E0"   # 可輸入欄(淡黃)

    def F(sz=11, b=False, color=BLACK):
        return Font(name=FN, size=sz, bold=b, color=color)
    def fill(c):  return PatternFill("solid", fgColor=c)
    def box(c=LGREY, st="thin"):
        s = Side(style=st, color=c); return Border(left=s, right=s, top=s, bottom=s)
    C = Alignment(horizontal="center", vertical="center", wrap_text=True)
    L = Alignment(horizontal="left", vertical="center", wrap_text=True)
    Rr = Alignment(horizontal="right", vertical="center")
    thin_box = box(); mid_box = box(EVA_MID)

    def put(ws, row, col, value, font, bg=None, align=None, border=thin_box, fmt=None):
        """寫入一格並一次設定字型、底色、對齊、框線與數字格式。"""
        cell = ws.cell(row=row, column=col)
        if value is not None: cell.value = value
        if font: cell.font = font
        if bg: cell.fill = fill(bg)
        if align: cell.alignment = align
        if border: cell.border = border
        if fmt: cell.number_format = fmt
        return cell

    def band(ws, rng, value, font, bg, align=None):
        """合併一段儲存格並填滿底色(標題列、說明列)。"""
        ws.merge_cells(rng)
        top = ws[rng.split(":")[0]]
        top.value, top.font = value, font
        if align: top.alignment = align
        for row in ws[rng]:
            for cell in row: cell.fill = fill(bg)

    def new_sheet(title, tab, widths, index=None):
        ws = wb.create_sheet(title, index)
        ws.sheet_properties.tabColor = tab
        ws.sheet_view.showGridLines = False
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        return ws

    # ---- 共用「依目標值雙向漸層」著色：達標(≥目標)綠、越高越深綠；未達標(<目標)紅、越低越深紅(無黃色) ----
    _GRAD_GREEN = [(0.20, "1B7E3F", "FFFFFF"), (0.10, "4CAE6A", "06402B"),
                   (0.03, "86CF9C", "06402B"), (0.00, "CDEBD6", "06402B")]
    _GRAD_RED   = [(-0.03, "F7D6D4", "7A1B17"), (-0.10, "ED9C97", "7A1B17"),
                   (-0.20, "DE6A63", "FFFFFF"), (None,  "B5261E", "FFFFFF")]
    def _grad_fill_rule(cond, bg, fg):
        # 條件式格式須以 start/end color 設定實心「儲存格底色」(僅 fgColor 在部分 Excel 不顯示)
        return FormulaRule(formula=[cond],
                           fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                           font=Font(name=FN, color=fg, bold=True), stopIfTrue=True)
    def add_target_gradient(ws, cell_range, anchor, tgt):
        """對 cell_range 依「分數−目標」雙向著色。
        anchor=範圍左上格(相對基準)；tgt=目標儲存格參照。"""
        guard = f'ISNUMBER({anchor}),{tgt}<>""'
        for thr, bg, fg in _GRAD_GREEN:
            ws.conditional_formatting.add(cell_range, _grad_fill_rule(
                f"AND({guard},{anchor}-{tgt}>={thr})", bg, fg))
        for thr, bg, fg in _GRAD_RED:
            cond = (f"AND({guard},{anchor}-{tgt}>={thr})" if thr is not None
                    else f"AND({guard},{anchor}<{tgt})")
            ws.conditional_formatting.add(cell_range, _grad_fill_rule(cond, bg, fg))

    # ============================ 3. 建立工作簿 ============================
    BIG = {}                                                  # 儲存時直接寫出的大型明細(見 save_book)
    # ---- 明細資料表寫入器(來源資料，供公式引用)；可用於全新建立或更新模式 ----
    def write_data_sheet(wb, name, dataframe):
        ws = wb.create_sheet(name)
        ws.sheet_properties.tabColor = EVA_MID
        cols = list(dataframe.columns)
        ws.append(cols)
        for cell in ws[1]:
            cell.font = F(10, True, WHITE); cell.fill = fill(EVA_GREEN)
            cell.alignment = C; cell.border = thin_box
        if FAST:                                   # 資料列於儲存時直接寫出，不逐格建立物件
            BIG[name] = (len(dataframe) + 1, rows_xml(frame_cells(dataframe, ws, text=True), len(dataframe), 2))
        else:
            append_rows(ws, dataframe)
        # 寬度
        widths = {"問卷編號": 11, "會員卡別": 9, "國籍": 8, "搭機年度": 9, "搭機月份": 9,
                  "班機編號": 11, "機型": 7, "艙等": 13, "起飛城市": 9, "填答來源": 10,
                  "性別": 8, "構面": 15, "分數": 7, "關聯分數": 9, "原因選項": 34, "細項": 30,
                  "待改善原因": 36}
        for i, c in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = widths.get(c, 12)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{len(dataframe)+1}"
        ws.sheet_view.showGridLines = False

    # ---- 「清單」頁之月份清單與連動清單寫入器；全新建立與更新模式共用，避免兩邊內容不一致 ----
    # 「區域以下」的維度 → 依所選區域連動(靜態具名清單 + INDIRECT)
    DEP_DIMS = ["起飛城市", "班機編號", "機型", "艙等", "會員卡別", "國籍", "性別", "填答來源"]
    DIMKEY = {"起飛城市": "城", "班機編號": "機", "機型": "型", "艙等": "艙",
              "會員卡別": "卡", "國籍": "國", "性別": "性", "填答來源": "源"}   # 具名清單前綴
    # 舊版單格月份選項 → (起月, 迄月)；升級舊檔時用來轉換原本的選擇
    OLD_MONTH_PRESETS = {"Q1（1-3月）": (1, 3), "Q2（4-6月）": (4, 6), "Q3（7-9月）": (7, 9), "Q4（10-12月）": (10, 12),
                         "上半年（1-6月）": (1, 6), "下半年（7-12月）": (7, 12)}

    def write_month_list(wb_, cells, sdf, old_sdf=None):
        """寫入各頁起月/迄月的下拉清單，並接上輸入格；FULL/DATA_ONLY 共用。cells 同 setup_month_ranges。
        M 欄：每頁 12 列(1~12)，該頁所選年度沒有資料的月份加註「（尚未匯入）」；N 欄：已匯入的「年度-月份」。
        起訖月預設為已匯入的第一個月～最後一個月。更新時(old_sdf=更新前的明細)，仍是預設範圍者隨資料延伸，
        使用者自選的範圍則保留。"""
        def imported(df):
            """已匯入的 [(年度, 月份)]，由小到大。"""
            d = df[["搭機年度", "搭機月份"]].drop_duplicates()
            months = pd.to_numeric(d["搭機月份"], errors="coerce").fillna(0)
            return sorted((y, int(m)) for y, m in zip(filter_text(d["搭機年度"]), months) if 1 <= m <= 12)

        def span(pairs, sel):
            """所選年度已匯入的 (第一個月, 最後一個月)。"""
            ms = [m for y, m in pairs if sel in ("全部", y)]
            return (min(ms), max(ms)) if ms else (1, 12)
        wl = wb_["清單"]
        for r in range(1, max(80, wl.max_row) + 1):
            for col in "MNOP":
                if wl[f"{col}{r}"].value is not None:
                    wl[f"{col}{r}"] = None
        for col, title in (("M", "月份(各頁)"), ("N", "已匯入月份")):
            wl[f"{col}1"] = title
            wl[f"{col}1"].font = F(9, True, WHITE); wl[f"{col}1"].fill = fill(EVA_GREEN)
        for col in "OP":
            wl[f"{col}1"].fill = PatternFill()
        have = imported(sdf)
        had = imported(old_sdf) if old_sdf is not None and len(old_sdf) else []
        for i, (y, m) in enumerate(have, 2):
            wl[f"N{i}"] = f"{y}-{m}"
        for lr, sn, col, row, _lo, _hi in cells:
            ws_ = wb_[sn]
            ci = ws_[f"{col}{row}"].column
            end_col = get_column_letter(ci + 1)
            ycol, lab = (end_col, "B") if sn == "互動查詢" else (col, get_column_letter(ci - 1))
            by_year = ws_[f"{lab}{row - 1}"].value == "搭機年度"            # 年度篩選就在月份的上一列
            yref = f"'{sn}'!${ycol}${row - 1}"
            year = f'IF({yref}="全部","*",{yref}&"")' if by_year else '"*"'
            top = 2 + (lr - 2) * 12
            for m in range(1, 13):
                wl[f"M{top + m - 1}"] = f'=IF(COUNTIF($N$2:$N${len(have) + 1},{year}&"-{m}")>0,{m},"{m}{NOT_IMPORTED}")'
            sel = str(ws_[f"{ycol}{row - 1}"].value) if by_year else "全部"
            ends = (f"{col}{row}", f"{end_col}{row}")
            chosen = [str(ws_[ref].value or "").replace(NOT_IMPORTED, "") for ref in ends]
            if chosen in (["1", "12"], [str(m) for m in span(had, sel)]):      # 未自選(舊版預設為 1~12)
                for ref, m in zip(ends, span(have, sel)):
                    ws_[ref].value = m
            else:                                              # 選了尚未匯入的月份、這次已匯入 → 去掉加註
                for ref, m in zip(ends, chosen):
                    if any(str(mm) == m and sel in ("全部", y) for y, mm in have):
                        ws_[ref].value = int(m)
            refs = {f"{col}{row}", f"{end_col}{row}"}
            for dv in [d for d in ws_.data_validations.dataValidation if refs & set(str(d.sqref).split())]:
                ws_.data_validations.dataValidation.remove(dv)
            for ref, fmt, src, title in (
                    (f"{col}{row}", '0"月起";0"月起";0"月起";@"起"', f"'清單'!$M${top}:$M${top + 11}", "起月"),
                    (f"{end_col}{row}", '"至"0"月";"至"0"月";"至"0"月";"至"@',          # 迄月只列出不早於起月者
                     f"OFFSET('清單'!$M${top},'清單'!$Q${lr}-1,0,13-'清單'!$Q${lr},1)", "迄月")):
                cell = ws_[ref]
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
                dv = DataValidation(type="list", formula1=src, allow_blank=False)
                dv.promptTitle = title; dv.prompt = f"請點選下拉選單；全年請選 1 月起、至 12 月。{NOT_IMPORTED}＝所選年度還沒有該月資料"
                ws_.add_data_validation(dv); dv.add(cell)
                dim = ws_.column_dimensions[cell.column_letter]
                dim.width = max(dim.width or 0, 15)               # 下拉選單與欄同寬，須容得下加註文字
            a, b = f"${col}${row}", f"${end_col}${row}"
            for ref, zc, default in ((a, "Q", 1), (b, "Z", 12)):
                wl[f"{zc}{lr}"] = f"=IFERROR(VALUE(SUBSTITUTE('{sn}'!{ref},\"{NOT_IMPORTED}\",\"\")),{default})"
            late = f"清單!$Q${lr}>清單!$Z${lr}"                      # 起月晚於迄月 → 紅底提醒
            rules = [r for cf in ws_.conditional_formatting for r in cf.rules if r.formula in ([f"{a}>{b}"], [late])]
            for rule in rules:
                rule.formula = [late]
            if not rules:
                ws_.conditional_formatting.add(f"{col}{row}:{end_col}{row}", FormulaRule(
                    formula=[late], fill=PatternFill(start_color="F7D6D4", end_color="F7D6D4", fill_type="solid"),
                    font=Font(color="B5261E", bold=True)))

    def month_cells(wb_):
        """找出現有檔案各頁的起月/迄月輸入格(由清單 Q 欄公式得知位置)。"""
        found = []
        for lr in range(2, 12):
            m = re.search(r"\('?([^'!(]+)'?!\$([A-Z]+)\$(\d+)", str(wb_["清單"][f"Q{lr}"].value or ""))
            if m and m[1] in wb_.sheetnames:
                found.append((lr, m[1], m[2], int(m[3]), None, None))
        return found

    def setup_month_ranges(wb_, cells):
        """將各頁月份篩選排成「起月～迄月」兩格；下拉與公式引用由 write_month_list 接上。
        cells=[(清單列號, 分頁, 起月欄, 列號, 起月, 迄月)]；迄月在起月右側一欄。FULL/DATA_ONLY 共用。"""
        for lr, sn, col, row, lo, hi in cells:
            ws_ = wb_[sn]
            ci = ws_[f"{col}{row}"].column
            end_col = get_column_letter(ci + 1)
            if sn != "互動查詢":                          # 右側面板：加寬為三欄，其他條件的輸入格跨兩欄
                lab = get_column_letter(ci - 1)
                ws_.column_dimensions[col].width = max(ws_.column_dimensions[col].width or 0, 13)
                ws_.column_dimensions[end_col].width = max(ws_.column_dimensions[end_col].width or 0, 13)
                if f"{lab}2:{col}2" in [str(m) for m in ws_.merged_cells.ranges]:
                    ws_.unmerge_cells(f"{lab}2:{col}2")
                    ws_.merge_cells(f"{lab}2:{end_col}2")
                r = 4
                while ws_[f"{lab}{r}"].value and not str(ws_[f"{lab}{r}"].value).startswith("↑"):
                    if r != row:
                        ws_[f"{end_col}{r}"].border = box(EVA_GOLD, "medium")
                        ws_.merge_cells(f"{col}{r}:{end_col}{r}")
                    r += 1
            for ref, val in ((f"{col}{row}", lo), (f"{end_col}{row}", hi)):
                cell = ws_[ref]
                cell.value = val
                cell.font = F(11 if sn == "互動查詢" else 9, True, BLACK)
                cell.fill = fill(INPUT_FILL); cell.border = box(EVA_GOLD, "medium")

    def old_month_cells(wb_):
        """找出舊版檔案的單格月份篩選(由清單 Q 欄的查表公式得知位置)，並換算原本選擇的起訖月。"""
        found = []
        for lr in range(2, 12):
            m = re.search(r"VLOOKUP\('?([^'!(]+)'?!\$([A-Z]+)\$(\d+),", str(wb_["清單"][f"Q{lr}"].value or ""))
            if not m:
                continue
            sn, col, row = m[1], m[2], int(m[3])
            old = wb_[sn][f"{col}{row}"].value
            lo, hi = OLD_MONTH_PRESETS.get(old, (1, 12))
            if str(old).isdigit():
                lo = hi = int(old)
            if sn == "互動查詢":
                col = "C"                                 # 原輸入格 D8 改為迄月，左側 C8 為起月
            found.append((lr, sn, col, row, lo, hi))
        return found

    def write_linked_lists(wb_, wl, sdf, lists):
        """(重新)寫入依區域/城市連動之清單區塊(AN 欄起)與具名範圍，回傳 (區域數, 城市數)。"""
        base_col = 40                   # 連動清單區塊起始欄(AN…)；避開既有 A–AK 欄
        for row in wl.iter_rows(min_col=base_col):
            for cell in row:
                cell.value = None
        prefixes = "|".join([*DIMKEY.values(), "機城"])
        for name in [n for n in wb_.defined_names if re.fullmatch(rf"(?:{prefixes})_\d+", n)]:
            del wb_.defined_names[name]
        blocks = [0]

        def _write_block(name, items):  # 以一欄寫入「全部+items」並建立具名範圍
            col = get_column_letter(base_col + blocks[0]); blocks[0] += 1
            wl[f"{col}1"] = name; wl[f"{col}1"].font = F(8, True, WHITE); wl[f"{col}1"].fill = fill(EVA_MID)
            seq = ["全部"] + list(items)
            for i, v in enumerate(seq, 2):
                wl[f"{col}{i}"] = v
            wb_.defined_names[name] = DefinedName(name, attr_text=f"清單!${col}$2:${col}${len(seq) + 1}")

        _pairs = {}

        def _vals(key, value, d):
            if (key, d) not in _pairs:                       # 先去除重複組合，不必每次掃描全部明細
                cs = [pd.factorize(sdf[c]) for c in (key, d)]
                pair = pd.unique((cs[0][0] + 1) * (len(cs[1][1]) + 1) + cs[1][0] + 1)
                k, v = pair // (len(cs[1][1]) + 1), pair % (len(cs[1][1]) + 1)
                got = _pairs[key, d] = {}
                for a, b_ in zip(k.tolist(), v.tolist()):
                    if a and b_:
                        got.setdefault(cs[0][1][a - 1], []).append(str(cs[1][1][b_ - 1]))
            vals = list(dict.fromkeys(_pairs[key, d].get(value, [])))      # 數字 321 與文字 321 視為同一項
            return order_cards(vals) if d == "會員卡別" else sorted(vals)

        regions = [r for r in lists["區域"] if r != "全部"]        # 與清單 F 欄(rows3..)同序
        cities = [c for c in lists["起飛城市"] if c != "全部"]      # 與清單 E 欄(rows3..)同序
        # 各依賴維度 × 區域：<前綴>_0=全部、<前綴>_<i>=第 i 區域實際出現的值
        for d in DEP_DIMS:
            _write_block(f"{DIMKEY[d]}_0", [v for v in lists[d] if v != "全部"])
            for i, rg in enumerate(regions, 1):
                _write_block(f"{DIMKEY[d]}_{i}", _vals("區域", rg, d))
        # 班機編號【額外】依城市之清單(機城_0=全部、機城_<j>=第 j 城市之班機)，供「城市→班機」連動
        _write_block("機城_0", [f for f in lists["班機編號"] if f != "全部"])
        for j, ct in enumerate(cities, 1):
            _write_block(f"機城_{j}", _vals("起飛城市", ct, "班機編號"))
        return len(regions), len(cities)

    # ---- 欄寬調整；全新建立與更新模式共用。只加寬、不縮小，保留使用者自行加寬的欄 ----
    def text_units(text):
        """估算文字所需欄寬單位：半形字 1、全形字 2.1。"""
        return sum(2.1 if ord(ch) > 0x2E7F else 1 for ch in str(text))

    def split_grouped_columns(ws_, limit=60):
        """Excel 存檔會把相鄰同寬的欄併成一筆(如 C:G)；先拆成單欄再調整，否則寫出的欄範圍重疊會使檔案毀損。"""
        dims = ws_.column_dimensions
        for key, dim in list(dims.items()):
            lo, hi = dim.min, dim.max
            if not lo or not hi or hi <= lo or lo > limit:
                continue
            width, hidden, style = dim.width, dim.hidden, dim._style
            del dims[key]
            for a, b in [(c, c) for c in range(lo, min(hi, limit) + 1)] + ([(limit + 1, hi)] if hi > limit else []):
                new = dims[get_column_letter(a)]
                new.min, new.max, new.width, new.hidden, new._style = a, b, width, hidden, style

    def fit_columns(wb_, reasons, sat_df, rsn_df):
        """調整各分頁欄寬使文字完整顯示；reasons=目前所有待改善原因文字，sat_df/rsn_df=兩張明細的完整資料。"""
        reason_w = min(200, max([text_units(n) for n in reasons if n] or [0]) + 2)
        no_wrap = Alignment(horizontal="left", vertical="center", wrap_text=False)

        def _at_least(ws_, cols, width):
            for col in cols:
                dim = ws_.column_dimensions[col]
                dim.width = max(dim.width or 0, width)

        def _one_line(ws_, col, rows):
            for r in rows:
                ws_[f"{col}{r}"].alignment = no_wrap
                ws_.row_dimensions[r].height = None        # 清除舊檔因換行而撐高的列高

        for ws_ in wb_.worksheets:
            if ws_.sheet_state != "visible":
                continue
            split_grouped_columns(ws_)
            name = ws_.title
            if name == "使用說明":
                _at_least(ws_, "C", 80)
                for r in range(6, ws_.max_row + 1):        # C:D 合併的長文字，Excel 不會自動調整列高
                    v = ws_[f"C{r}"].value
                    if isinstance(v, str) and any(str(m) == f"C{r}:D{r}" for m in ws_.merged_cells.ranges):
                        lines = -(-text_units(v) // 92)
                        if lines > 1:
                            ws_.row_dimensions[r].height = 15 * lines
            elif name == "互動查詢":
                _at_least(ws_, "C", 11)
                _at_least(ws_, "D", 25)
                _at_least(ws_, "GHIJ", reason_w / 4)       # TOP10 原因為 G:J 合併
                _one_line(ws_, "G", range(19, 29))
            elif name == "年度目標達成":
                _at_least(ws_, "BH", 25)                   # 「機場臨櫃報到+登機服務」
                for c in ws_["B"]:
                    if isinstance(c.value, str) and c.value.startswith("提示："):
                        c.alignment = L; ws_.row_dimensions[c.row].height = 28
            elif name == "問卷項目總覽":
                _at_least(ws_, "EFGJ", 15)
                _at_least(ws_, "H", max(24, reason_w))
                _one_line(ws_, "H", range(5, 5 + len(DIM_ORDER)))
            elif name == "交叉分析":
                _at_least(ws_, "CDEFGI", 15)
            elif name == "城市排行":
                _at_least(ws_, "CEFGHIK", 15)
            elif name == "原因解析":
                _at_least(ws_, "G", 15)
                _at_least(ws_, "C", max(40, reason_w))
                n = sum(1 for c in ws_["N"][5:] if c.value)    # 該頁原因清單在 N 欄(N6 起)
                _one_line(ws_, "C", range(6, 6 + n))
            elif name in ("滿意度明細", "原因明細"):
                df = sat_df if name == "滿意度明細" else rsn_df    # 用資料表的不重複值計算，比逐格掃描快很多
                for i, col in enumerate(df.columns, 1):
                    head = text_units(col) + 4             # 預留篩選箭頭
                    body = max((text_units(v) for v in df[col].dropna().unique()), default=0) + 2
                    _at_least(ws_, [get_column_letter(i)], min(200, max(head, body)))

    # ---- 標題尾翼標誌與「達標狀態」；全新建立與更新模式(升級舊檔)共用 ----
    def add_title_logos(wb_):
        """於各分頁的綠底標題列左側放置長榮尾翼標誌；已有圖片的分頁略過，不重複加入。"""
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
        from openpyxl.drawing.xdr import XDRPositiveSize2D
        from openpyxl.utils.units import pixels_to_EMU
        png = base64.b64decode(EVA_TAIL_B64)

        def _place(ws_, row, col, box_px, height):
            """box_px=標題列總高(像素)，標誌於其中垂直置中。"""
            img = XLImage(io.BytesIO(png))
            size = XDRPositiveSize2D(pixels_to_EMU(round(img.width * height / img.height)), pixels_to_EMU(height))
            img.anchor = OneCellAnchor(ext=size, _from=AnchorMarker(
                col=col - 1, colOff=pixels_to_EMU(8), row=row - 1, rowOff=pixels_to_EMU((box_px - height) // 2)))
            ws_.add_image(img)

        for sn in ("使用說明", "互動查詢", "年度目標達成", "問卷項目總覽", "交叉分析", "城市排行", "原因解析"):
            if sn not in wb_.sheetnames or wb_[sn]._images:
                continue
            ws_ = wb_[sn]
            if sn in ("使用說明", "互動查詢"):         # 標題跨兩列
                r0, c0 = (2, 2) if sn == "使用說明" else (1, 1)
                ws_.row_dimensions[r0].height = ws_.row_dimensions[r0 + 1].height = 21
                _place(ws_, r0, c0, 56, 40)
                continue
            rows = [2]
            if sn == "交叉分析":                       # 每個交叉表各有標題列
                rows = [c.row for c in ws_["B"] if isinstance(c.value, str) and " × 服務" in c.value]
            for r in rows:
                ws_.row_dimensions[r].height = 30
                cell = ws_.cell(row=r, column=2)
                if cell.alignment.horizontal == "left":  # 靠左標題 → 縮排讓出標誌位置
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=5)
                _place(ws_, r, 2, 40, 28)

    def write_target_status(wb_):
        """互動查詢「達標狀態」(H10:K12)：單一項目顯示與目標值之差距；「全部」無單一目標值，改列達標項數。
        各項目的筆數/平均公式由 H7、F7 改換項目條件而得，故與畫面篩選條件完全一致。"""
        wd, wt = wb_["互動查詢"], wb_["目標參照"]
        T = "目標參照!"
        ind = f"INDIRECT(\"'{YSHEET}'!\"&$A$12&$B$12)"
        wt["C12"] = f'=IF($A$12="","",IF({ind}="","",{ind}))'      # 動態目標值(目標留空→空白，避免被當成 0)
        for j, h in enumerate(("項目", "筆數", "平均", "目標", "達標(1/0)")):
            wt.cell(row=1, column=14 + j, value=h)
        for r, dim in enumerate(DIM_ORDER, 2):             # N..R 欄，各項目一列
            def _for_item(fx):
                return (fx.replace("清單!$AB$6", f'"{dim}"').replace("清單!$AG$6", '"##NONE##"')
                          .replace("$H$7", f"$O${r}"))
            tgt = f"INDIRECT(\"'{YSHEET}'!{ITEM_TGT_COL[dim]}\"&$B$12)"
            wt[f"N{r}"] = dim
            wt[f"O{r}"] = _for_item(wd["H7"].value)
            wt[f"P{r}"] = _for_item(wd["F7"].value)
            wt[f"Q{r}"] = f'=IF({tgt}="","",{tgt})'
            wt[f"R{r}"] = f'=IF(AND(ISNUMBER(P{r}),ISNUMBER(Q{r})),IF(ROUND(P{r}-Q{r},6)>=0,1,0),"")'
        last = 1 + len(DIM_ORDER)
        wt["N9"] = "可判定項數"; wt["R9"] = f"=COUNT(R2:R{last})"
        wt["N10"] = "達標項數"; wt["R10"] = f"=SUM(R2:R{last})"
        wt["N11"] = "未達標項目"
        wt["R11"] = "=MID(" + "&".join(f'IF(R{r}=0,"、"&N{r},"")' for r in range(2, last + 1)) + ",2,200)"

        for rng in [str(m) for m in wd.merged_cells.ranges if str(m) == "H11:K12"]:
            wd.unmerge_cells(rng)                          # 舊版為兩列合併
        for rng, font in (("H11:K11", F(16, True, EVA_GOLD)), ("H12:K12", F(10, True, GREY))):
            for row in wd[rng]:
                for cell in row:
                    cell.border = thin_box; cell.fill = fill(WHITE)
            wd.merge_cells(rng)
            top = wd[rng.split(":")[0]]
            top.font = font
            top.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
        wd["H10"] = "達標狀態"
        avg, tg = "$F$7", T + "$C$12"
        gap = f"ROUND({avg}-{tg},6)"
        wd["H11"] = (f'=IF($D$6="全部",IF({T}$R$9=0,"—",{T}$R$10&" / "&{T}$R$9&" 項達標"),'
                     f'IF(AND(ISNUMBER({avg}),ISNUMBER({tg})),IF({gap}>=0,"達標","未達標"),"—"))')
        wd["H12"] = (f'=IF($D$6="全部",IF({T}$R$9=0,"樣本不足或未設定目標值",'
                     f'IF({T}$R$10={T}$R$9,"各項目皆達標","未達標："&{T}$R$11)),'
                     f'IF(NOT(ISNUMBER({tg})),"未設定目標值",IF(NOT(ISNUMBER({avg})),"樣本不足，不列計",'
                     f'IF({gap}=0,"與目標值相同",IF({gap}>0,"高於","低於")&"目標 "&'
                     f'IF(ABS({gap})<0.005,"不到 0.01",TEXT(ABS({gap}),"0.00"))&" 分")'
                     f'&"（目標 "&TEXT({tg},"0.00")&"）")))')
        for cond, color in ((f'OR($H$11="達標",AND($D$6="全部",{T}$R$9>0,{T}$R$10={T}$R$9))', "1B7E3F"),
                            ('$H$11="未達標"', "B5261E")):
            wd.conditional_formatting.add("H11:K12", FormulaRule(formula=[cond], font=Font(color=color, bold=True)))

    # ---- 模式判斷 ----
    # 成品不存在、或加 --rebuild / EVA_REBUILD=1、或 UPDATE_MODE="FULL" → 「全新建立」(重建所有分頁)。
    # 成品已存在、未指定 --rebuild，且 UPDATE_MODE="DATA_ONLY" → 「資料更新模式」(只換明細+清單下拉，保留人工維護)。
    _DATA_ONLY = (not _REBUILD) and (UPDATE_MODE == "DATA_ONLY") and os.path.exists(OUTPUT_FILE)
    if _DATA_ONLY:
        from openpyxl import load_workbook
        PROGRESS.stage(-3)
        _fast = fast_load(OUTPUT_FILE, ("滿意度明細", "原因明細"))
        wb = _fast[0] if _fast else load_workbook(OUTPUT_FILE)
        if not _fast:
            note_slow(OUTPUT_FILE, "既有明細")
        PROGRESS.stage(-2)
        # 舊版成品含「分析圖表」頁籤，現已不再提供 → 一併移除
        if "分析圖表" in wb.sheetnames:
            _act = wb.active.title
            del wb["分析圖表"]
            wb.active = wb.sheetnames.index(_act if _act in wb.sheetnames else "互動查詢")
            print("　已移除舊版「分析圖表」頁籤。")

        # ---- 增量更新：以現有明細為準，只把「新問卷編號」的資料往下新增；重複者忽略 ----
        def _read_detail_df(sheet, columns):
            rows = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                rows.append(row); PROGRESS.row()
            return pd.DataFrame(rows, columns=[c.value for c in sheet[1]]) if rows else pd.DataFrame(columns=columns)

        ws_sat = wb["滿意度明細"]; ws_rsn = wb["原因明細"]
        if _fast:
            (_ex_sat, _xml_sat), (_ex_rsn, _xml_rsn) = _fast[1]["滿意度明細"], _fast[1]["原因明細"]
        else:
            _ex_sat = _read_detail_df(ws_sat, list(sat.columns))
            _ex_rsn = _read_detail_df(ws_rsn, list(rsn.columns))
        # ---- 修正舊版寫入的既有列：篩選欄空白或帶 .0、後來才列入對照的城市區域 ----
        def _repair(name, ex):
            """逐欄修正既有列(同時改 ex 與工作表)，回傳改了幾格。"""
            names = [str(c) if c is not None and list(ex.columns).index(c) == i else f"（未命名{i}）"
                     for i, c in enumerate(ex.columns)]   # 使用者加註的欄可能沒有標題或重複，合併時須能區分
            ex.columns = names
            n = 0
            if not len(ex):
                return n
            real = ex["問卷編號"].notna()
            for c in [c for c in (*_FILTER_COLS, "區域") if c in names]:
                if c == "區域":
                    new = ex["起飛城市"].map(CITY_TO_REGION)
                    mask = real & (ex[c] == "其他") & new.notna()
                else:
                    new = filter_text(ex[c])
                    text = by_unique(ex[c], lambda u: u.map(lambda v: isinstance(v, str) or pd.isna(v)).astype(bool))
                    mask = real & text & (new != ex[c].astype(object))      # 使用者轉成數字的格子比對結果相同，不必改
                if not mask.any():
                    continue
                vals, j = new[mask].tolist(), names.index(c)
                ex[c] = ex[c].astype(object)
                ex.loc[mask, c] = vals
                if _fast:
                    _fast[1][name][1].args[0].replace(j, mask.to_numpy(), vals)
                else:
                    for i, v in zip(np.flatnonzero(mask), vals):
                        wb[name].cell(row=int(i) + 2, column=j + 1).value = v
                n += len(vals)
            return n
        _fixed = _repair("滿意度明細", _ex_sat) + _repair("原因明細", _ex_rsn)
        if _fixed:
            print(f"　已修正既有明細 {_fixed:,} 格：空白的篩選欄補為「{BLANK}」、統一數字格式與城市所屬區域。")
        _no_score = int((pd.to_numeric(_ex_sat["分數"], errors="coerce").isna() & _ex_sat["問卷編號"].notna()).sum()) if len(_ex_sat) else 0
        if _no_score:
            print(f"　⚠ 既有明細有 {_no_score:,} 列沒有分數，會使平均偏低；請刪除這些列，或以 FULL(重建所有頁籤)重新產生一次。")
        _no_item = int((_ex_sat["構面"].isna() & _ex_sat["問卷編號"].notna()).sum()) if len(_ex_sat) else 0
        if _no_item:
            print(f"　⚠ 既有明細有 {_no_item:,} 列沒有滿意度項目(如舊版保留的子題)，未計入分析；請以 FULL(重建所有頁籤)重新產生一次。")
        # 內容已被清空的列不算既有問卷
        _ex_sat_ids, _ex_rsn_ids = (set(survey_ids(x["問卷編號"][x["問卷編號"].notna() | x["構面"].notna()])) if len(x) else set()
                                    for x in (_ex_sat, _ex_rsn))
        # 新資料 = 問卷編號尚未存在於現有明細者(整份問卷視為一筆，已存在即略過)
        _new_sat = sat[~survey_ids(sat["問卷編號"]).isin(_ex_sat_ids)].copy()
        _new_rsn = rsn[~survey_ids(rsn["問卷編號"]).isin(_ex_rsn_ids)].copy()
        _skip_q = survey_ids(sat["問卷編號"]).isin(_ex_sat_ids).sum()

        def _same_order(new, ex):
            """使用者在明細中間插入欄位時，新資料依現有標題的位置寫入，不可錯欄。"""
            names = list(ex.columns)
            if names[:len(new.columns)] == list(new.columns) or not set(new.columns) <= set(names):
                return new
            new = new.reindex(columns=names).astype(object)
            return new.where(new.notna(), None)
        _new_sat, _new_rsn = _same_order(_new_sat, _ex_sat), _same_order(_new_rsn, _ex_rsn)
        # 往下新增(不重建、不更動既有列)
        if _fast:
            for _n, _old, _xml, _new in (("滿意度明細", _ex_sat, _xml_sat, _new_sat), ("原因明細", _ex_rsn, _xml_rsn, _new_rsn)):
                BIG[_n] = (1 + len(_old) + len(_new), itertools.chain(
                    _xml(), rows_xml(frame_cells(_new, wb[_n], text=True), len(_new), 2 + len(_old))))
        else:
            append_rows(ws_sat, _new_sat)
            append_rows(ws_rsn, _new_rsn)
        _last_sat = BIG["滿意度明細"][0] if _fast else ws_sat.max_row
        _last_rsn = BIG["原因明細"][0] if _fast else ws_rsn.max_row
        ws_sat.auto_filter.ref = f"A1:{get_column_letter(len(_new_sat.columns))}{_last_sat}"
        ws_rsn.auto_filter.ref = f"A1:{get_column_letter(len(_new_rsn.columns))}{_last_rsn}"
        _added_sat, _added_rsn = len(_new_sat), len(_new_rsn)

        # 累積後資料(現有 + 新增)→ 重新推導清單，使下拉含全部累積期間之分類
        _comb_sat = pd.concat([_ex_sat, _new_sat], ignore_index=True) if len(_ex_sat) else _new_sat
        _comb_rsn = pd.concat([_ex_rsn, _new_rsn], ignore_index=True) if len(_ex_rsn) else _new_rsn
        for _df_c in (_comb_sat, _comb_rsn):
            for _c in ("搭機年度", "搭機月份"):
                _df_c[_c] = _to_int_str(_df_c[_c])
        LISTS, REASON_LIST = build_lists(_comb_sat, _comb_rsn)

        # ---- 同步刷新「清單」分頁類別欄 + 各分頁下拉選單範圍(依累積後資料) ----
        # 僅改寫類別值欄(A~P、R)、連動清單(AN 欄起)與下拉來源/查表範圍；完全不動條件轉換欄(AB~AF)與
        # 最主要原因格線公式(U~Y)，分析分頁之人工維護亦不受影響。
        _list_cols = list(LISTS.keys())
        _cat_changes = _dv_changes = 0
        _CLR_HI = 1200   # 類別欄清除上限(預留班機編號等長清單之成長空間)
        if "清單" in wb.sheetnames:
            wl = wb["清單"]
            # (1) 重寫類別欄 A..L(含「全部」)；先清殘列再寫新值，標題列(第1列)保留
            for j, key in enumerate(_list_cols, 1):
                col = get_column_letter(j)
                for r in range(2, _CLR_HI + 1):
                    wl[f"{col}{r}"] = None
                for i, v in enumerate(LISTS[key], 2):
                    wl[f"{col}{i}"] = v
                _cat_changes += 1
            # (2) 原因清單(R 欄)
            for r in range(2, _CLR_HI + 1):
                wl[f"R{r}"] = None
            for i, v in enumerate(REASON_LIST, 2):
                set_text(wl[f"R{i}"], v)
            # (3) 原因格線來源(T 欄)：項目數不變→就地更新；有變動→保留並提示改用 --rebuild
            _oldT = [str(wl[f"T{r}"].value) for r in range(2, _CLR_HI + 1) if wl[f"T{r}"].value not in (None, "")]
            _known = {x.lower() for x in _oldT}
            if len(_known) < len(_oldT):
                print("　⚠ 待改善原因中有只差大小寫的重複項目，會重複計算；請以 FULL(重建所有頁籤)重新產生一次。")
            if not {x.lower() for x in REASON_LIST} <= _known | {NO_REASON}:
                print("　⚠ 出現新的待改善原因，『原因解析』等分頁尚未納入；請以 FULL(重建所有頁籤)重新產生一次。")
            # (4) 月份清單與起訖月篩選(舊版單格月份一併轉換)、連動清單，以及引用它們的查表公式範圍
            _month_cells = old_month_cells(wb)
            if _month_cells:
                for _sn in {c[1] for c in _month_cells}:
                    split_grouped_columns(wb[_sn])
                setup_month_ranges(wb, _month_cells)
                print("　已將各分頁的月份篩選改為「起月～迄月」。")
            _month_cells = _month_cells or month_cells(wb)
            for _sn in {c[1] for c in _month_cells}:
                split_grouped_columns(wb[_sn])
            write_month_list(wb, _month_cells, _comb_sat, _ex_sat)
            _n_regions, _n_cities = write_linked_lists(wb, wl, _comb_sat, LISTS)
            for _col, _pat, _rng in (("AK", r"\$F\$3:\$F\$\d+", f"$F$3:$F${2 + _n_regions}"),
                                     ("AK", r"\$E\$3:\$E\$\d+", f"$E$3:$E${2 + _n_cities}")):
                for r in range(2, wl.max_row + 1):
                    _fx = wl[f"{_col}{r}"].value
                    if isinstance(_fx, str) and _fx.startswith("="):
                        wl[f"{_col}{r}"] = re.sub(_pat, lambda _m, _rng=_rng: _rng, _fx)
            # (5) 重新指向所有分頁下拉(資料驗證)範圍 → 對應新清單長度
            _new_end = {get_column_letter(j): len(LISTS[key]) + 1
                        for j, key in enumerate(_list_cols, 1)}
            _new_end["R"] = len(REASON_LIST) + 1
            for ws_any in wb.worksheets:
                dvs = getattr(ws_any, "data_validations", None)
                if not dvs:
                    continue
                for dv in dvs.dataValidation:
                    if dv.type != "list" or not dv.formula1 or "清單" not in dv.formula1:
                        continue
                    try:
                        rhs = dv.formula1.split("!", 1)[1]            # $E$2:$E$58
                        first = rhs.split(":")[0]                     # $E$2
                        letters = "".join(c for c in first.lstrip("$") if c.isalpha())
                    except Exception:
                        continue
                    if letters in _new_end:
                        dv.formula1 = f"'清單'!${letters}$2:${letters}${_new_end[letters]}"
                        _dv_changes += 1

        # ---- 同步更新各分頁標題之資料期間與概況數字(依累積後資料)；只替換期間/數字，其餘文字保留 ----
        _p_tw, _p_tight, _p_en, _ = period_labels(_comb_sat)
        _n_survey = survey_ids(_comb_sat["問卷編號"]).replace("", None).nunique()
        _RE_TW = r"\d{4} 年 \d{1,2} 月(?: ～ \d{4} 年 \d{1,2} 月（共 \d+ 個月別）)?"
        _RE_TIGHT = r"\d{4}年\d{1,2}月(?:～\d{4}年\d{1,2}月)?"
        _RE_EN = r"\([A-Z0-9]{1,3} \d{4}(?: – [A-Z0-9]{1,3} \d{4})?\)"
        _title_rules = [
            ("使用說明", "B4", [(_RE_TW, _p_tw)]),
            ("互動查詢", "A3", [(_RE_TW, _p_tw), (_RE_EN, f"({_p_en})")]),
            ("年度目標達成", "B2", [(_RE_TIGHT, _p_tight)]),
            ("問卷項目總覽", "B2", [(_RE_TIGHT, _p_tight)]),
        ]
        for _sn, _addr, _rules in _title_rules:
            _cell = wb[_sn][_addr] if _sn in wb.sheetnames else None
            _ok = _cell is not None and isinstance(_cell.value, str)
            for _pat, _new in _rules:
                if _ok and re.search(_pat, _cell.value):
                    _cell.value = re.sub(_pat, lambda _m, _new=_new: _new, _cell.value, count=1)
                else:
                    print(f"　⚠ 『{_sn}』{_addr} 找不到資料期間文字(可能已人工修改)，未更新。")
        if "互動查詢" in wb.sheetnames:
            for _row in wb["互動查詢"].iter_rows(max_row=5):
                for _cell in _row:
                    if isinstance(_cell.value, str) and "問卷回覆" in _cell.value and not _cell.value.startswith("="):
                        _v = re.sub(r"問卷回覆 [\d,]+ 份", f"問卷回覆 {_n_survey:,} 份", _cell.value)
                        _cell.value = re.sub(r"評分紀錄 [\d,]+ 筆", f"評分紀錄 {len(_comb_sat):,} 筆", _v)
        if "使用說明" in wb.sheetnames:
            _ov = dict(overview_rows(_comb_sat, len(_comb_rsn), _n_survey, _p_tw))
            for _r in range(6, 20):
                _k = wb["使用說明"].cell(row=_r, column=2).value
                if _k in _ov and _k != "涵蓋服務項目":
                    wb["使用說明"].cell(row=_r, column=3).value = _ov[_k]
        # 舊檔的會員卡別順序：交叉分析各列公式依 B 欄卡別計算，改寫 B 欄即可重新排列
        if "交叉分析" in wb.sheetnames:
            _wx = wb["交叉分析"]
            _hd = next((c.row for c in _wx["B"] if str(c.value or "").startswith("會員卡別 × 服務")), None)
            if _hd:
                _rows = []
                while _wx.cell(row=_hd + 2 + len(_rows), column=2).value not in (None, ""):
                    _rows.append(str(_wx.cell(row=_hd + 2 + len(_rows), column=2).value))
                for _i, _v in enumerate(order_cards(_rows)):
                    _wx.cell(row=_hd + 2 + _i, column=2).value = _v
        # 舊檔的城市排行：後來才列入對照的城市，更新其區域
        if "城市排行" in wb.sheetnames:
            for _b, _c in wb["城市排行"].iter_rows(min_row=5, min_col=2, max_col=3):
                if _c.value == "其他" and _b.value in CITY_TO_REGION:
                    _c.value = CITY_TO_REGION[_b.value]
        if upgrade_formulas(wb):
            print("　已更新舊檔的待改善原因統計公式。")
        fit_columns(wb, REASON_LIST, _comb_sat, _comb_rsn)
        # 舊檔升級：加上標題尾翼標誌、「綜合滿意度等級」改為「達標狀態」
        add_title_logos(wb)
        if "互動查詢" in wb.sheetnames and wb["互動查詢"]["H10"].value == "綜合滿意度等級":
            write_target_status(wb)
            print("　已將「綜合滿意度等級」改為「達標狀態」。")
        # 舊檔「年度目標達成」只列出建檔當時的年度 → 有新年度時提示重建
        if YSHEET in wb.sheetnames:
            _listed = {str(wb[YSHEET].cell(row=_r, column=2).value) for _r in range(_Y_SC_R0, _Y_SC_R0 + 30)}
            _absent = sorted(set(_comb_sat["搭機年度"].astype(str)) & _data_years - _listed)
            if _absent:
                print(f"　⚠ 『{YSHEET}』未列出 {'、'.join(_absent)} 年，請以 FULL(重建所有頁籤)重新產生一次。")

        PROGRESS.stage(-1)
        save_book(wb, OUTPUT_FILE, BIG)
        print(f"　已更新各分頁標題之資料期間：{_p_tw}")
        print(f"【更新模式：DATA_ONLY 增量更新】新增明細：滿意度 {_added_sat} 列、原因 {_added_rsn} 列"
              f"(略過已存在問卷 {_skip_q} 列)。")
        print(f"　以現有明細為準往下新增，重複問卷自動忽略；累積明細現為 滿意度 {_last_sat - 1} 列、"
              f"原因 {_last_rsn - 1} 列。")
        print(f"　已依累積資料刷新『清單』類別欄({_cat_changes} 欄)與下拉範圍({_dv_changes} 處)；"
              f"分析分頁與人工維護維持原樣。")
        # 分析表的列於建檔時固定，新分類不會自動加列 → 提示重建
        def _listed_values(sn, d):
            """該分析表目前列出的分類；同一頁有多張表，須分開比對。"""
            col = [None if c.value is None else str(c.value) for c in wb[sn]["B"]]
            head = next((i for i, v in enumerate(col) if v and v.startswith(f"{d} × ")), None)
            if sn != "交叉分析" or head is None:
                return set(col)
            return set(itertools.takewhile(bool, col[head + 2:]))
        for _sn, _d in (("城市排行", "起飛城市"), ("交叉分析", "機型"), ("交叉分析", "會員卡別"),
                        ("交叉分析", "艙等"), ("交叉分析", "區域")):
            if _sn in wb.sheetnames:
                _rows = _listed_values(_sn, _d)
                _new_vals = [v for v in LISTS[_d] if v != "全部" and v not in _rows]
                if _new_vals:
                    print(f"　⚠ 『{_sn}』未列出新的{_d}：{'、'.join(_new_vals)}；請以 FULL(重建所有頁籤)重新產生一次。")
        print(f"已儲存：{OUTPUT_FILE}")
        sys.exit(0)

    # 全新建立模式(首次建檔 / UPDATE_MODE=FULL 重建 / --rebuild)
    if os.path.exists(OUTPUT_FILE):
        print(f"【重建模式：{'--rebuild' if _REBUILD else 'FULL'}】成品已存在，將以最新資料重建所有頁籤"
              f"(目標值取本次設定，不保留 Excel 內人工編輯)。")
    else:
        print(f"【首次建檔】將建立全部頁籤。")
    PROGRESS.stage(-2)
    wb = Workbook()

    write_data_sheet(wb, "滿意度明細", sat)
    write_data_sheet(wb, "原因明細", rsn)

    # ---- 3b. 清單表(下拉式選單來源；隱藏) ----
    ws_list = wb.create_sheet("清單")
    ws_list.sheet_state = "hidden"
    wsT = wb.create_sheet("目標參照")      # 目標著色輔助頁(獨立，避免與「清單」下拉來源欄衝突)
    wsT.sheet_state = "hidden"
    TGT = "目標參照"
    list_cols = list(LISTS.keys())
    for j, key in enumerate(list_cols, 1):
        col = get_column_letter(j)
        ws_list[f"{col}1"] = key
        ws_list[f"{col}1"].font = F(10, True, WHITE); ws_list[f"{col}1"].fill = fill(EVA_GREEN)
        for i, v in enumerate(LISTS[key], 2):
            ws_list[f"{col}{i}"] = v
    # 原因清單放在 R 欄
    ws_list["R1"] = "原因選項清單"; ws_list["R1"].font = F(10, True, WHITE); ws_list["R1"].fill = fill(EVA_GREEN)
    for i, v in enumerate(REASON_LIST, 2):
        set_text(ws_list[f"R{i}"], v)
    LIST_RANGE = {key: f"'清單'!${get_column_letter(j)}$2:${get_column_letter(j)}${len(LISTS[key])+1}"
                  for j, key in enumerate(list_cols, 1)}

    # ============================ 4. 公式產生器 + 各分頁篩選基礎建設 ============================
    SATq = "'滿意度明細'"; RSNq = "'原因明細'"
    def sat_col(c): return f"{SATq}!${c}${sat_lo}:${c}${sat_hi}"
    def rsn_col(c): return f"{RSNq}!${c}${rsn_lo}:${c}${rsn_hi}"

    # 維度 -> 明細欄位字母(滿意度明細 / 原因明細)；區域為新增之末欄(滿意度明細 N、原因明細 P)
    SAT_COL = {"構面":"L","會員卡別":"B","國籍":"C","搭機年度":"D","搭機月份":"E",
               "班機編號":"F","機型":"G","艙等":"H","起飛城市":"I","填答來源":"J","性別":"K","區域":"N"}
    RSN_COL = {"構面":"J","會員卡別":"B","國籍":"C","班機編號":"D","機型":"E","艙等":"F",
               "起飛城市":"G","填答來源":"H","性別":"I","搭機年度":"N","搭機月份":"O","區域":"P"}
    # 各分頁篩選面板專用：在「清單」表以一欄存放「條件轉換」儲存格(全部→*)，列號固定如下
    # 篩選條件主排序(所有頁籤一致)：構面→年度→月份→區域→城市→班機→機型→艙等→卡別→國籍→性別→來源
    MASTER_ORDER = ["構面", "搭機年度", "搭機月份", "區域", "起飛城市", "班機編號",
                    "機型", "艙等", "會員卡別", "國籍", "性別", "填答來源"]
    def _ord(dims):  # 依主排序排列維度子集
        return [d for d in MASTER_ORDER if d in dims]

    DIM_CRIT_ROW = {d: i + 2 for i, d in enumerate(MASTER_ORDER)}       # 構面=2 … 來源=13
    DIM_LABEL = {"構面": "滿意度項目"}                                 # 顯示用標籤(其餘同名)
    # 各分頁的條件轉換欄(互動查詢沿用既有 AB；其餘分頁各自一欄)
    CRIT_OV, CRIT_CR, CRIT_CT, CRIT_RS = "AC", "AD", "AE", "AF"
    # 各分頁的篩選維度集合(均含「區域」)，一律依主排序呈現
    OV_DIMS = _ord(["會員卡別","艙等","機型","區域","起飛城市","國籍","班機編號","填答來源","性別","搭機年度","搭機月份"])
    CR_DIMS = _ord(["區域","起飛城市","國籍","班機編號","填答來源","性別","搭機年度","搭機月份"])
    CT_DIMS = _ord(["會員卡別","艙等","機型","區域","國籍","班機編號","填答來源","性別","搭機年度","搭機月份"])
    RS_DIMS = _ord(["構面","會員卡別","艙等","機型","區域","起飛城市","國籍","班機編號","填答來源","性別","搭機年度","搭機月份"])

    # ====== 搭機月份「起月～迄月」範圍篩選 ==========================================
    # 各頁以兩格選擇起月與迄月，月份篩選一律視為「介於 起月～迄月」之數值範圍。
    # 各頁(含互動查詢)之「起訖月」查找格：Q=起月, Z=迄月(輸入格與公式由 setup_month_ranges 設定)
    _MONTH_LH = {}                          # 索引(各頁 crit_col / "互動查詢") -> (起月參照, 迄月參照)
    _mlh_row = [1]
    _month_cells = []
    def _alloc_month_lh(sheet, col, row):
        _mlh_row[0] += 1; r = _mlh_row[0]
        _month_cells.append((r, sheet, col, row, 1, 12))
        return f"清單!$Q${r}", f"清單!$Z${r}"
    # 預先為各分頁面板與互動查詢配置起訖月查找格(於任何配對公式產生前)
    _PANEL_MONTH = [(CRIT_OV, "問卷項目總覽", OV_DIMS, 10, 4),
                    (CRIT_CR, "交叉分析", CR_DIMS, 9, 4),
                    (CRIT_CT, "城市排行", CT_DIMS, 11, 4),
                    (CRIT_RS, "原因解析", RS_DIMS, 7, 4)]
    for _cc, _sn, _dims, _lcol, _trow in _PANEL_MONTH:
        _MONTH_LH[_cc] = _alloc_month_lh(_sn, get_column_letter(_lcol + 1), _trow + _dims.index("搭機月份"))
    _MONTH_LH["互動查詢"] = _alloc_month_lh("互動查詢", "C", 8)   # 互動查詢月份篩選格 C8(起)、D8(迄)

    def _month_range_pair(col_ref, lo_hi):
        lo, hi = lo_hi
        return f'{col_ref},">="&{lo},{col_ref},"<="&{hi}'

    def pairs(dims, crit_col, colf, colmap):   # 給 COUNTIFS/AVERAGEIFS 的「明細範圍,條件」配對
        return ",".join(_month_range_pair(colf(colmap[d]), _MONTH_LH[crit_col]) if d == "搭機月份" else
                        f"{colf(colmap[d])},清單!${crit_col}${DIM_CRIT_ROW[d]}" for d in dims)
    def sat_pairs(dims, crit_col): return pairs(dims, crit_col, sat_col, SAT_COL)
    def rsn_pairs(dims, crit_col): return pairs(dims, crit_col, rsn_col, RSN_COL)

    def build_filter_panel_v(ws, sheet_name, dims, crit_col, label_col, top_row=4):
        """於分頁右側建立垂直篩選面板：含標題、各維度下拉輸入格(資料驗證)，
           並在『清單』表 {crit_col} 欄建立『全部→*』條件轉換儲存格，供 COUNTIFS/AVERAGEIFS 引用。"""
        Lc, Ic = label_col, label_col + 1
        Lcl, Icl = get_column_letter(Lc), get_column_letter(Ic)
        ws.merge_cells(start_row=2, start_column=Lc, end_row=2, end_column=Ic)
        t = ws.cell(row=2, column=Lc, value="▍篩選條件(本頁)")
        t.font = F(10.5, True, WHITE); t.fill = fill(EVA_MID); t.alignment = C
        ws.cell(row=2, column=Ic).fill = fill(EVA_MID)
        # 本頁「區域」「起飛城市」輸入格 → 供區域以下維度 / 城市→班機 連動(Req3)
        _panel_city_ref = None
        _panel_reg_ref = f"'{sheet_name}'!${Icl}${top_row + dims.index('區域')}"
        _panel_regidx = _region_idx(_panel_reg_ref)
        if "起飛城市" in dims:
            _panel_city_ref = f"'{sheet_name}'!${Icl}${top_row + dims.index('起飛城市')}"
        for i, dim in enumerate(dims):
            rr = top_row + i
            lab = ws.cell(row=rr, column=Lc, value=DIM_LABEL.get(dim, dim))
            lab.font = F(9, True, EVA_GREEN); lab.fill = fill(EVA_LIGHT2); lab.alignment = L; lab.border = thin_box
            inp = ws.cell(row=rr, column=Ic, value="全部")
            inp.font = F(9, True, BLACK); inp.alignment = C; inp.fill = fill(INPUT_FILL); inp.border = box(EVA_GOLD, "medium")
            if dim == "班機編號":
                _src = _flight_source(_panel_reg_ref, _panel_regidx, _panel_city_ref)
            elif dim in DEP_DIMS:
                _src = _dep_source(dim, _panel_regidx)
            elif dim == "搭機月份":
                continue                       # 起月/迄月兩格由 setup_month_ranges 設定
            else:
                _src = LIST_RANGE[dim]
            dv = DataValidation(type="list", formula1=_src, allow_blank=False)
            dv.prompt = "請點選下拉選單"; dv.promptTitle = DIM_LABEL.get(dim, dim)
            ws.add_data_validation(dv); dv.add(inp)
            ws_list[f"{crit_col}{DIM_CRIT_ROW[dim]}"] = (
                f"=IF('{sheet_name}'!${Icl}${rr}=\"全部\",\"*\",'{sheet_name}'!${Icl}${rr}&\"\")")
        ws.column_dimensions[Lcl].width = 12
        ws.column_dimensions[Icl].width = 13
        hint = ws.cell(row=top_row + len(dims), column=Lc, value="↑ 黃底可下拉篩選")
        hint.font = F(8, False, GREY)

    # 構面 × 原因 次數矩陣(隱藏，供「問卷項目總覽」找出各構面最主要原因；隨該頁篩選連動)
    G_REASON_LO = 2
    G_REASON_HI = 1 + len(REASON_LIST)        # T2:T{...}
    for i, v in enumerate(REASON_LIST, G_REASON_LO):
        set_text(ws_list[f"T{i}"], v)
    _OV_GRID_PAIRS = rsn_pairs(OV_DIMS, CRIT_OV)   # 問卷項目總覽篩選 -> 套用到原因次數矩陣
    GRID_COL = {}  # 構面 -> 欄位字母
    for d_idx, dim in enumerate(DIM_ORDER):
        gcol = get_column_letter(21 + d_idx)  # U,V,W,X,Y
        GRID_COL[dim] = gcol
        ws_list[f"{gcol}1"] = dim
        for i in range(G_REASON_LO, G_REASON_HI + 1):
            ws_list[f"{gcol}{i}"] = (
                f"=COUNTIFS({rsn_col('J')},{gcol}$1,"
                f"{rsn_col('Q')},{reason_criterion(f'$T{i}')},{_OV_GRID_PAIRS})")
    GRID_REASON_RNG = f"清單!$T${G_REASON_LO}:$T${G_REASON_HI}"

    # ============================ 4b. 互動查詢專用篩選條件 ============================
    # 篩選格 D6..D17 依 MASTER_ORDER 排列；(資料欄, 篩選格)由維度→欄位對照自動推導。
    _DASH_ROW = {d: 6 + i for i, d in enumerate(MASTER_ORDER)}   # 維度→互動查詢篩選列
    # ---- 效能關鍵：以 COUNTIFS/AVERAGEIFS 取代逐列 SUMPRODUCT ----
    # 在隱藏的「清單」表 AB 欄放 11 個「條件轉換」儲存格：選「全部」→ "*"(萬用字元，比對所有)，
    # 否則 → 該下拉值。COUNTIFS/AVERAGEIFS 原生函式遠快於 SUMPRODUCT，且不需逐列輔助公式。
    DASH = "互動查詢"
    ws_list["AB1"] = "條件轉換(全部→*)"; ws_list["AB1"].font = F(9, True, WHITE); ws_list["AB1"].fill = fill(EVA_GREEN)
    for fr in _DASH_ROW.values():
        # 一律以 &"" 強制轉文字：避免 Excel 將數字外觀之下拉值(機型321、年度2026、班機等)
        # 存成數值，導致 COUNTIFS 以數值條件比對文字明細欄位而配不到(篩選後無資料)。
        ws_list[f"AB{fr}"] = f'=IF({DASH}!$D${fr}="全部","*",{DASH}!$D${fr}&"")'
    CRIT = {fr: f"清單!$AB${fr}" for fr in _DASH_ROW.values()}   # 篩選列 -> 條件儲存格參照

    # ---- 合併構面支援(僅互動查詢)：構面條件拆成 A/B 兩格，公式以兩段相加實作 OR ----
    # 選「全部」→A="*",B=哨符；選單一構面→A=該值,B=哨符；選合併項→A=第1構面,B=第2構面。
    _MERGED_FACE = [(nm, cs) for nm, cs in YEAR_ITEMS if len(cs) > 1]   # [(合併名,[構面1,構面2]),...]
    _NONE = "##NONE##"                                                  # 對不到任何列的哨符
    _d6 = f"{DASH}!$D$6"
    _faceA = f'IF({_d6}="全部","*",'
    _faceB = ""
    for nm, cs in _MERGED_FACE:
        _faceA += f'IF({_d6}="{nm}","{cs[0]}",'
        _faceB += f'IF({_d6}="{nm}","{cs[1]}",'
    _faceA += _d6 + ")" * (1 + len(_MERGED_FACE))
    _faceB += f'"{_NONE}"' + ")" * len(_MERGED_FACE)
    ws_list["AB6"] = "=" + _faceA                     # 構面A(覆寫原通用條件)
    ws_list["AG6"] = "=" + _faceB                     # 構面B(第2構面或哨符)
    FACE_A, FACE_B = "清單!$AB$6", "清單!$AG$6"
    # 互動查詢 D6 專用「構面(含合併)」下拉清單，放在清單 AH 欄
    _face_list = list(LISTS["構面"]) + [nm for nm, _ in _MERGED_FACE]
    ws_list["AH1"] = "構面(含合併)"; ws_list["AH1"].font = F(9, True, WHITE); ws_list["AH1"].fill = fill(EVA_GREEN)
    for i, v in enumerate(_face_list, 2):
        ws_list[f"AH{i}"] = v
    FACE_PLUS_RANGE = f"'清單'!$AH$2:$AH${len(_face_list) + 1}"

    def dash_pairs(colf, colmap):  # 互動查詢：項目以外各條件的「範圍,條件」配對
        return ",".join(_month_range_pair(colf(colmap[d]), _MONTH_LH["互動查詢"]) if d == "搭機月份" else
                        f"{colf(colmap[d])},{CRIT[fr]}" for d, fr in _DASH_ROW.items() if d != "構面")

    SCORE = sat_col("M")           # 分數欄範圍(數值)

    # ---- 合併構面：移除構面後之基礎條件 + 兩段相加之度量產生器(供互動查詢) ----
    PAIRS_SAT_BASE = dash_pairs(sat_col, SAT_COL)
    PAIRS_RSN_BASE = dash_pairs(rsn_col, RSN_COL)
    SAT_FACE, RSN_FACE = sat_col("L"), rsn_col("J")   # 構面欄範圍(滿意度明細L / 原因明細J)

    def cnt_sat(extra=""):    # 兩段 COUNTIFS 相加(A 段 + B 段)，extra 為額外條件(如分數)
        return (f"(COUNTIFS({PAIRS_SAT_BASE},{SAT_FACE},{FACE_A}{extra})"
                f"+COUNTIFS({PAIRS_SAT_BASE},{SAT_FACE},{FACE_B}{extra}))")
    def sum_sat():            # 兩段 SUMIFS(分數)相加
        return (f"(SUMIFS({SCORE},{PAIRS_SAT_BASE},{SAT_FACE},{FACE_A})"
                f"+SUMIFS({SCORE},{PAIRS_SAT_BASE},{SAT_FACE},{FACE_B}))")
    def cnt_rsn(extra=""):    # 原因明細兩段 COUNTIFS 相加
        return (f"(COUNTIFS({PAIRS_RSN_BASE},{RSN_FACE},{FACE_A}{extra})"
                f"+COUNTIFS({PAIRS_RSN_BASE},{RSN_FACE},{FACE_B}{extra}))")

    # ============================ 5. 互動查詢儀表板 ============================
    ws = wb.create_sheet("互動查詢", 0)
    ws.sheet_properties.tabColor = EVA_GREEN
    ws.sheet_view.showGridLines = False
    # 欄寬
    for col, w in {"A": 2.5, "B": 14, "C": 9, "D": 20, "E": 2.5,
                   "F": 15, "G": 12, "H": 13, "I": 12, "J": 13, "K": 13, "L": 2.5}.items():
        ws.column_dimensions[col].width = w

    def merge_set(rng, value="", font=None, fillc=None, align=C, border=None, numfmt=None):
        ws.merge_cells(rng)
        top = rng.split(":")[0]
        cell = ws[top]
        cell.value = value
        if font: cell.font = font
        if fillc: cell.fill = fill(fillc)
        if align: cell.alignment = align
        if numfmt: cell.number_format = numfmt
        if border:
            for r in ws[rng]:
                for cc in r: cc.border = border
        return cell

    # 標題列
    merge_set("A1:L2", "長榮航空　旅客滿意度互動分析儀表板", F(20, True, WHITE), EVA_GREEN, C)
    merge_set("A3:L3", f"EVA AIR  Passenger Satisfaction Interactive Dashboard　│　資料期間：{PERIOD_TW} ({PERIOD_EN})",
              F(10, True, WHITE), EVA_MID, C)
    merge_set("A4:L4", f"操作說明：請於左側【篩選條件】點選下拉選單(可選「全部」)，右側分析結果將即時更新　│　"
                       f"問卷回覆 {sat['問卷編號'].nunique():,} 份，評分紀錄 {n_sat:,} 筆",
              F(9, False, GREY), WHITE, C)

    # ── 篩選條件區 (左) ──
    merge_set("B5:D5", "▍篩選條件", F(12, True, EVA_GREEN), EVA_LIGHT, L, mid_box)
    # ====================== Req3：依區域連動下拉(區域以下所有維度) ======================
    # 為「區域以下」每個維度，預先建立『每區域該維度實際出現的值』之靜態具名清單(<前綴>_<區域序號>)，
    # 並以 MATCH 取得所選區域之序號、INDIRECT 拼出對應清單。全部為一般公式(無動態陣列/無非法字元)，
    # Excel 各版本皆接受、openpyxl 可正確寫出，不會被修復移除。所有頁籤共用這些具名清單。
    # 清單內容由 write_linked_lists 寫入(FULL/DATA_ONLY 共用)。
    _n_regions, _n_cities = write_linked_lists(wb, ws_list, sat, LISTS)

    # 連動輔助格配置器(清單 AK 欄)：每個下拉所需的序號/名稱字串各佔一格，確保唯一
    _REGION_LIST_RNG = f"清單!$F$3:$F${2 + _n_regions}"
    _CITY_LIST_RNG = f"清單!$E$3:$E${2 + _n_cities}"
    _akrow = [1]
    def _alloc_cell(formula):
        _akrow[0] += 1
        ws_list[f"AK{_akrow[0]}"] = formula
        return f"清單!$AK${_akrow[0]}"
    def _region_idx(region_ref):     # 區域→序號(全部/找不到→0)
        return _alloc_cell(f"=IFERROR(MATCH({region_ref},{_REGION_LIST_RNG},0),0)")
    def _dep_source(dim, regidx_cell):   # 一般依賴維度：依區域連動
        return f'=INDIRECT("{DIMKEY[dim]}_"&{regidx_cell})'
    def _flight_source(region_ref, regidx_cell, city_ref):
        # 班機：選了城市→該城市班機；只選區域→該區域班機；皆全部→全部班機
        if city_ref is None:
            return f'=INDIRECT("機_"&{regidx_cell})'
        cityidx = _alloc_cell(f"=IFERROR(MATCH({city_ref},{_CITY_LIST_RNG},0),0)")
        namec = _alloc_cell(f'=IF({city_ref}<>"全部","機城_"&{cityidx},'
                            f'IF({region_ref}<>"全部","機_"&{regidx_cell},"機_0"))')
        return f'=INDIRECT({namec})'

    # 各篩選下拉來源：構面用「含合併」清單(Req1)；區域以下維度依區域連動；班機改依城市為主(Req3)。
    DV_SOURCE = {d: LIST_RANGE[d] for d in MASTER_ORDER}
    DV_SOURCE["構面"] = FACE_PLUS_RANGE
    _dash_reg_ref = f"{DASH}!$D${_DASH_ROW['區域']}"
    _dash_regidx = _region_idx(_dash_reg_ref)
    for d in DEP_DIMS:
        DV_SOURCE[d] = _dep_source(d, _dash_regidx)
    DV_SOURCE["班機編號"] = _flight_source(_dash_reg_ref, _dash_regidx, f"{DASH}!$D${_DASH_ROW['起飛城市']}")
    for key, r in _DASH_ROW.items():
        label = DIM_LABEL.get(key, key)
        put(ws, r, 2, label, F(11, True, EVA_GREEN), EVA_LIGHT2, L)
        put(ws, r, 3, None, None, EVA_LIGHT2)
        dcell = put(ws, r, 4, "全部", F(11, True, BLACK), INPUT_FILL, C, box(EVA_GOLD, "medium"))
        if key == "搭機月份":
            continue                           # 起月/迄月兩格由 setup_month_ranges 設定
        dv = DataValidation(type="list", formula1=DV_SOURCE[key], allow_blank=False)
        dv.prompt = "請點選下拉選單"; dv.promptTitle = label
        ws.add_data_validation(dv); dv.add(dcell)

    # ── 分析結果區 (右) ──
    merge_set("F5:K5", "▍即時分析結果", F(12, True, EVA_GREEN), EVA_LIGHT, L, mid_box)

    # KPI 卡片 (三張)：平均分數 / 回覆筆數 / 滿意占比(4-5)
    def kpi(label_rng, val_rng, label, formula, numfmt, big=20, valcolor=EVA_GREEN):
        merge_set(label_rng, label, F(10, True, WHITE), EVA_MID, C, thin_box)
        merge_set(val_rng, formula, F(big, True, valcolor), WHITE, C, thin_box, numfmt)

    kpi("F6:G6", "F7:G9", "平均滿意度分數",
        f'=IF($H$7<={MIN_N},IF($H$7=0,"無資料","—"),IFERROR({sum_sat()}/$H$7,"無資料"))', "0.00")
    kpi("H6:I6", "H7:I9", "回覆筆數",
        f"={cnt_sat()}", "#,##0", big=20, valcolor=EVA_MID)
    kpi("J6:K6", "J7:K9", "滿意占比 (4-5分)",
        f'=IFERROR({cnt_sat(f",{SCORE}," + chr(34) + ">=4" + chr(34))}/$H$7,"—")',
        "0.0%", big=20, valcolor=EVA_GREEN)

    # 第二排：待改善占比 / 達標狀態
    kpi("F10:G10", "F11:G12", "待改善占比 (≤3分)",
        f'=IFERROR({cnt_sat(f",{SCORE}," + chr(34) + "<=3" + chr(34))}/$H$7,"—")',
        "0.0%", big=18, valcolor=EVA_ORANGE)
    merge_set("H10:K10", "達標狀態", F(10, True, WHITE), EVA_MID, C, thin_box)
    # H11/H12 內容於「目標參照」頁建立後由 write_target_status 寫入

    # 平均分數 F7：依「所選構面(D6)」取目標欄、「所選年度(D7)」取目標列，動態指向「年度目標達成」
    # 第三點對應目標儲存格(以 INDIRECT 組參照)；年度選「全部」或查無→回退當年度目標。
    # 所有輔助格放在獨立隱藏頁「目標參照」，避免覆蓋「清單」頁的下拉來源(城市/班機等)。
    _tgt_items = list(ITEM_TGT_COL.items())
    for _i, (_nm, _tgcol) in enumerate(_tgt_items):
        wsT[f"A{2 + _i}"] = _nm                              # 構面/合併名稱
        wsT[f"B{2 + _i}"] = _tgcol        # 第三點欄字母
    _ALAN_TBL = f"{TGT}!$A$2:$B${1 + len(_tgt_items)}"
    for _k, _yr in enumerate(YEAR_ROWS):
        wsT[f"D{2 + _k}"] = _yr                              # 年度
        wsT[f"E{2 + _k}"] = _Y_TG_R0 + _k                    # 對應第三點目標列
    _YR_TBL = f"{TGT}!$D$2:$E${1 + len(YEAR_ROWS)}"
    wsT["A12"] = f'=IFERROR(VLOOKUP({DASH}!$D$6,{_ALAN_TBL},2,FALSE),"")'                  # 構面→目標欄字母
    wsT["B12"] = f'=IFERROR(VLOOKUP({DASH}!$D$7,{_YR_TBL},2,FALSE),{_Y_TG_CUR_ROW})'       # 年度→目標列(全部/查無→當年度)
    add_target_gradient(ws, "F7", "$F$7", f"{TGT}!$C$12")
    write_target_status(wb)

    # ---- 問卷項目總覽/交叉分析/城市排行：著色目標亦隨『各頁自己的年度篩選』動態切換(同 F7 機制) ----
    #   於「目標參照」頁建立：年度→目標列(G欄) + 各構面動態目標(H..L欄，以 INDIRECT 取年度目標達成第三點)。
    #   各頁年度輸入格 = 標題欄(label_col)+1、列 = 面板首列(top_row)+該頁維度中『搭機年度』之索引。
    _DYN_SHEETS = [("問卷項目總覽", OV_DIMS, 10, 4, 2),
                   ("交叉分析",     CR_DIMS,  9, 4, 3),
                   ("城市排行",     CT_DIMS, 11, 4, 4)]
    SHEET_TGT = {}
    for _sn, _dims, _lcol, _trow, _hrow in _DYN_SHEETS:
        _yf = f"'{_sn}'!${get_column_letter(_lcol + 1)}${_trow + _dims.index('搭機年度')}"   # 該頁年度輸入格
        wsT[f"G{_hrow}"] = f'=IFERROR(VLOOKUP({_yf},{_YR_TBL},2,FALSE),{_Y_TG_CUR_ROW})'        # 年度→目標列
        _rowref = f"$G${_hrow}"
        _m = {}
        for _kk, _dim in enumerate(DIM_ORDER):                # 5 構面 → H..L 欄
            _hc = get_column_letter(8 + _kk)                  # H=8
            _ind = f"INDIRECT(\"'{YSHEET}'!{ITEM_TGT_COL[_dim]}\"&{_rowref})"
            wsT[f"{_hc}{_hrow}"] = f'=IF({_ind}="","",{_ind})'
            _m[_dim] = f"{TGT}!${_hc}${_hrow}"
        SHEET_TGT[_sn] = _m

    # ── 分數分布 (左下；因新增「區域」篩選，整體下移一列至18起) ──
    merge_set("B18:D18", "▍分數分布", F(12, True, EVA_GREEN), EVA_LIGHT, L, mid_box)
    for j, h in enumerate(("分數", "筆數", "占比")):
        put(ws, 19, 2 + j, h, F(10, True, WHITE), EVA_GREEN, C)
    score_labels = {5: "5分 非常滿意", 4: "4分 滿意", 3: "3分 普通", 2: "2分 不滿意", 1: "1分 非常不滿意"}
    for idx, sc in enumerate([5, 4, 3, 2, 1]):
        r = 20 + idx
        bg = EVA_LIGHT2 if idx % 2 else WHITE
        put(ws, r, 2, score_labels[sc], F(10), bg, L)
        put(ws, r, 3, f'={cnt_sat(f",{SCORE}," + chr(34) + "=" + str(sc) + chr(34))}', F(10), bg, Rr, thin_box, "#,##0")
        put(ws, r, 4, f'=IFERROR(C{r}/$H$7,"—")', F(10), bg, Rr, thin_box, "0.0%")
    # 合計列
    put(ws, 25, 2, "合計", F(10, True), EVA_LIGHT, L)
    put(ws, 25, 3, "=SUM(C20:C24)", F(10, True), EVA_LIGHT, Rr, thin_box, "#,##0")
    put(ws, 25, 4, "=IFERROR(SUM(D20:D24),0)", F(10, True), EVA_LIGHT, Rr, thin_box, "0.0%")
    # 筆數 資料條
    ws.conditional_formatting.add("C20:C24",
        DataBarRule(start_type="num", start_value=0, end_type="max",
                    color=EVA_MID, showValue=True, minLength=None, maxLength=None))

    # ── 待改善原因 TOP10 (右下) ──
    merge_set("F17:K17", "▍三分(含)以下 待改善原因 TOP 10", F(12, True, EVA_GREEN), EVA_LIGHT, L, mid_box)
    ws.merge_cells("G18:J18")
    for col, h in ((6, "排名"), (7, "待改善原因"), (8, None), (9, None), (10, None), (11, "提及次數")):
        put(ws, 18, col, h, F(10, True, WHITE) if h else None, EVA_GREEN, C if h else None)

    def reason_calc(ws_, count):
        """隱藏計算區(N:P 欄，第 6 列起)：各原因次數與排序鍵(加極小值以列序打破同分)；回傳名次→(名稱公式, 次數公式)。"""
        for col in "NOP":
            ws_.column_dimensions[col].hidden = True
        for rr, name in enumerate(REASON_LIST, 6):
            set_text(ws_[f"N{rr}"], name)
            ws_[f"O{rr}"] = "=" + count(f"{rsn_col('Q')},{reason_criterion(f'$N{rr}')}")
            ws_[f"O{rr}"].number_format = "#,##0"
            ws_[f"P{rr}"] = f"=O{rr}+ROW()/100000"
        pre = "" if ws_ is ws else f"{ws_.title}!"
        N_, O_, P_ = (f"{pre}${c}$6:${c}${5 + len(REASON_LIST)}" for c in "NOP")
        return O_, lambda k: [f'=IFERROR(INDEX({x},MATCH(LARGE({P_},{k}),{P_},0)),"—")' for x in (N_, O_)]
    _, ranked = reason_calc(ws, lambda c: cnt_rsn("," + c))
    # TOP10 顯示
    for k in range(1, 11):
        r = 18 + k
        ws.merge_cells(f"G{r}:J{r}")
        name_f, count_f = ranked(k)
        put(ws, r, 6, k, F(10, True, EVA_GREEN), None, C)
        put(ws, r, 7, name_f, F(10), None, L)
        put(ws, r, 11, count_f, F(10, True, EVA_ORANGE), None, Rr, thin_box, "#,##0")
        for cc in [f"H{r}", f"I{r}", f"J{r}"]:
            ws[cc].border = thin_box
        fillc = EVA_LIGHT2 if k % 2 == 0 else WHITE
        for col in ["F", "G", "H", "I", "J", "K"]:
            ws[f"{col}{r}"].fill = fill(fillc)

    # 註腳（移到 TOP10 表格下方，避免覆蓋；TOP10 佔 19~28 列）
    merge_set("B30:L31",
        "【名詞說明】回覆筆數＝符合篩選之評分紀錄數；選擇單一「滿意度項目」時即等於該題回覆人數。"
        "「待改善原因」僅統計評分 3 分(含)以下之填答，可複選，故提及次數加總會大於人數。"
        "　艙等：商務艙(C)、豪華經濟艙(K)、經濟艙(Y)。詳細代碼對照請見「使用說明」分頁。",
        F(8.5, False, GREY), EVA_LIGHT2, L, thin_box)

    # 列高
    ws.row_dimensions[1].height = 20; ws.row_dimensions[2].height = 20
    for r in [7, 8, 9, 11, 12]:
        ws.row_dimensions[r].height = 22

    # ============================ 6. 問卷項目總覽 ============================
    ws2 = new_sheet("問卷項目總覽", EVA_MID, {"A": 3, "B": 18, "C": 12, "D": 12, "E": 13, "F": 13, "G": 13, "H": 24})
    band(ws2, "B2:H2", f"各問卷項目滿意度總覽　({PERIOD_TW_TIGHT})", F(15, True, WHITE), EVA_GREEN, C)
    # 本頁專用篩選面板(右側 J/K 欄)；OV_P 套入各公式，最主要原因隨之連動(矩陣已含篩選)
    build_filter_panel_v(ws2, "問卷項目總覽", OV_DIMS, CRIT_OV, label_col=10, top_row=4)
    OV_P = sat_pairs(OV_DIMS, CRIT_OV)
    for j, h in enumerate(("問卷項目", "平均分數", "回覆人數", "滿意占比(4-5)", "普通占比(3)", "待改善占比(≤3)", "最主要待改善原因")):
        put(ws2, 4, 2 + j, h, F(10.5, True, WHITE), EVA_MID, C)
    for i, dim in enumerate(DIM_ORDER):
        r = 5 + i
        bg, n = EVA_LIGHT2 if i % 2 else WHITE, f'COUNTIFS({sat_col("L")},$B{r},{OV_P}'
        put(ws2, r, 2, dim, F(11, True, EVA_GREEN), bg, L)
        # 最主要原因：該構面下原因次數最大者(取自隱藏矩陣，已隨本頁篩選連動)
        grid_rng = f"清單!${GRID_COL[dim]}${G_REASON_LO}:${GRID_COL[dim]}${G_REASON_HI}"
        for col, v, fmt in ((3, f'=IF($D{r}<={MIN_N},"—",IFERROR(AVERAGEIFS({SCORE},{sat_col("L")},$B{r},{OV_P}),"—"))', "0.00"),
                            (4, f"={n})", "#,##0"),
                            *((c, f'=IFERROR({n},{SCORE},"{op}")/$D{r},"—")', "0.0%") for c, op in ((5, ">=4"), (6, "=3"), (7, "<=3")))):
            put(ws2, r, col, v, None, bg, Rr if col == 4 else C, thin_box, fmt)
        put(ws2, r, 8, top_reason_formula(GRID_REASON_RNG, grid_rng), F(9.5), bg, L)
    # 各構面平均分數：依該構面之目標值雙向著色(達標綠/未達標紅)
    for i, dim in enumerate(DIM_ORDER):
        r = 5 + i
        add_target_gradient(ws2, f"C{r}", f"C{r}", SHEET_TGT["問卷項目總覽"][dim])
    note2 = ws2.cell(row=5 + len(DIM_ORDER) + 1, column=2,
        value="說明：滿意占比＝評4或5分之比例；待改善占比＝評3分(含)以下之比例。「最主要待改善原因」取自該項目3分以下填答中提及最多者。")
    note2.font = F(8.5, False, GREY); ws2.merge_cells(f"B{5+len(DIM_ORDER)+1}:H{5+len(DIM_ORDER)+1}")

    # ============================ 7. 交叉分析 (卡別/艙等/機型 × 構面 平均分數) ============================
    ws3 = new_sheet("交叉分析", EVA_MID, {"A": 3, "B": 16, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14})
    # 本頁專用篩選面板(右側 I/J 欄)；非交叉軸的維度才放入篩選
    build_filter_panel_v(ws3, "交叉分析", CR_DIMS, CRIT_CR, label_col=9, top_row=4)
    CR_P = sat_pairs(CR_DIMS, CRIT_CR)

    def avg_formula(field_col, r, dim_ref, crit):
        """列條件(B 欄)×服務項目的平均分數；回覆人數 <= MIN_N 顯示「—」。"""
        cond = f'{sat_col(field_col)},$B{r},{sat_col("L")},{dim_ref},{crit}'
        return f'=IF(COUNTIFS({cond})<={MIN_N},"—",IFERROR(AVERAGEIFS({SCORE},{cond}),"—"))'

    def cross_block(start_row, title, row_field_col, row_values):
        band(ws3, f"B{start_row}:G{start_row}", title, F(13, True, WHITE), EVA_GREEN, L)
        hr = start_row + 1
        for j, h in enumerate(["平均滿意度分數"] + DIM_ORDER):
            put(ws3, hr, 2 + j, h, F(9.5 if j else 10, True, WHITE), EVA_MID, C)
        for i, rv in enumerate(row_values):
            r, bg = hr + 1 + i, EVA_LIGHT2 if i % 2 else WHITE
            put(ws3, r, 2, rv, F(10.5, True, EVA_GREEN), bg, L)
            for j in range(len(DIM_ORDER)):
                put(ws3, r, 3 + j, avg_formula(row_field_col, r, f"{get_column_letter(3 + j)}${hr}", CR_P), F(10), bg, C, thin_box, "0.00")
        last = hr + len(row_values)
        # 各構面欄(C..G)依該構面之目標值雙向著色(引用年度目標達成第三點，隨本頁年度篩選切換)
        for j, dim in enumerate(DIM_ORDER if row_values else []):
            col = get_column_letter(3 + j)
            add_target_gradient(ws3, f"{col}{hr+1}:{col}{last}", f"{col}{hr+1}",
                                SHEET_TGT["交叉分析"][dim])
        return last + 2

    row = 2
    for dim, col in (("會員卡別", "B"), ("艙等", "H"), ("機型", "G"), ("區域", "N")):
        row = cross_block(row, f"{dim} × 服務項目　平均滿意度分數", col, LISTS[dim][1:])
    ws3.cell(row=row, column=2,
        value="色彩說明：綠色代表分數較高、紅色代表分數較低，可快速辨識相對弱項。「—」表示該組合無樣本。").font = F(8.5, False, GREY)
    ws3.merge_cells(f"B{row}:G{row}")

    # ============================ 8. 起飛城市排行 ============================
    ws4 = new_sheet("城市排行", EVA_MID, {"A": 3, "B": 11, "C": 14, "D": 11, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13})
    band(ws4, "B2:I2", "起飛城市 × 服務項目　平均滿意度分數排行　(含區域；可點欄位篩選/排序)", F(14, True, WHITE), EVA_GREEN, L)
    for j, h in enumerate(["起飛城市", "區域", "總回覆人數"] + DIM_ORDER):
        put(ws4, 4, 2 + j, h, F(9.5, True, WHITE), EVA_MID, C)
    # 本頁專用篩選面板(右側 K/L 欄)；城市為列軸，故篩選不含起飛城市(但含區域，可只看某區域內各站)
    build_filter_panel_v(ws4, "城市排行", CT_DIMS, CRIT_CT, label_col=11, top_row=4)
    CT_P = sat_pairs(CT_DIMS, CRIT_CT)
    cities = [v for v in LISTS["起飛城市"] if v != "全部"]
    for i, city in enumerate(cities):
        r, bg = 5 + i, EVA_LIGHT2 if i % 2 else WHITE
        put(ws4, r, 2, city, F(10, True, EVA_GREEN), bg, C)
        put(ws4, r, 3, CITY_TO_REGION.get(city, "其他"), F(9.5, True, EVA_MID), bg, C)   # 區域(靜態對應，依起飛城市)
        put(ws4, r, 4, f'=COUNTIFS({sat_col("I")},$B{r},{CT_P})', F(10), bg, Rr, thin_box, "#,##0")
        for j in range(len(DIM_ORDER)):
            put(ws4, r, 5 + j, avg_formula("I", r, f"{get_column_letter(5 + j)}$4", CT_P), F(10), bg, C, thin_box, "0.00")
    last4 = 4 + len(cities)
    ws4.auto_filter.ref = f"B4:I{last4}"
    ws4.freeze_panes = "B5"
    # 各構面欄(E..I)依該構面之目標值雙向著色(引用年度目標達成第三點，隨本頁年度篩選切換)
    for j, dim in enumerate(DIM_ORDER):
        col = get_column_letter(5 + j)
        add_target_gradient(ws4, f"{col}5:{col}{last4}", f"{col}5",
                            SHEET_TGT["城市排行"][dim])
    ws4.cell(row=last4 + 2, column=2,
        value="提示：點選標題列篩選箭頭可依任一項目或【區域】排序/篩選，快速找出各站、各區域表現相對較弱之服務環節。").font = F(8.5, False, GREY)
    ws4.merge_cells(f"B{last4+2}:I{last4+2}")

    # ============================ 9. 原因解析 (本頁可獨立篩選，全 29 項) ============================
    ws5 = new_sheet("原因解析", EVA_ORANGE, {"A": 3, "B": 6, "D": 12, "E": 12})
    band(ws5, "B2:E2", "三分(含)以下　待改善原因完整解析", F(15, True, WHITE), EVA_GREEN, L)
    band(ws5, "B3:E3", "※ 本頁可用右側【篩選條件】單獨篩選(含起飛城市、搭機年度/月份、滿意度項目等)；統計範圍即時連動，與互動查詢分頁互不影響。",
         F(9, False, GREY), EVA_LIGHT2, L)
    for j, h in enumerate(("排名", "待改善原因", "提及次數", "占全部比")):
        put(ws5, 5, 2 + j, h, F(10.5, True, WHITE), EVA_MID, C)
    # 本頁專用篩選面板(右側 G/H 欄，全 11 維度)
    build_filter_panel_v(ws5, "原因解析", RS_DIMS, CRIT_RS, label_col=7, top_row=4)
    RS_RP = rsn_pairs(RS_DIMS, CRIT_RS)
    ORNG2, ranked = reason_calc(ws5, lambda c: f"COUNTIFS({c},{RS_RP})")
    for k in range(1, len(REASON_LIST) + 1):
        r, bg = 5 + k, EVA_LIGHT2 if k % 2 == 0 else WHITE
        name_f, count_f = ranked(k)
        put(ws5, r, 2, k, F(10, True, EVA_GREEN), bg, C)
        put(ws5, r, 3, name_f, F(10), bg, L)
        put(ws5, r, 4, count_f, F(10, True, EVA_ORANGE), bg, Rr, thin_box, "#,##0")
        put(ws5, r, 5, f'=IFERROR(D{r}/SUM({ORNG2}),"—")', F(10), bg, Rr, thin_box, "0.0%")
    last5 = 5 + len(REASON_LIST)
    # 合計
    tr = last5 + 1
    put(ws5, tr, 3, "合計", F(10, True), EVA_LIGHT, Rr)
    put(ws5, tr, 4, f"=SUM(D6:D{last5})", F(10, True), EVA_LIGHT, Rr, thin_box, "#,##0")
    put(ws5, tr, 5, "100.0%", F(10, True), EVA_LIGHT, Rr, thin_box, "0.0%")
    ws5.conditional_formatting.add(f"D6:D{last5}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color=EVA_ORANGE, showValue=True))

    # ============================ 9b. 年度目標達成 (加權平均 + 合併項目 + 目標色彩) ============================
    # 計算方式：滿意度平均 = Σ(分數ᵢ × 人數ᵢ) / Σ人數ᵢ。本資料每列為一筆評分(人數=1)，
    # 故等同 Σ加權分子(分數) / Σ回覆人數(筆數)，以 SUMIFS/COUNTIFS 明確呈現；
    # 回覆人數 <= 5 不列計平均(顯示「—」)，惟回覆人數一律照實顯示。
    NI = len(YEAR_ITEMS)
    last_col = get_column_letter(2 + NI)
    wsY = new_sheet("年度目標達成", EVA_GOLD, {"A": 3, "B": 9, **{get_column_letter(3 + j): 15 for j in range(NI)}})

    def _y_band(rrow, text):
        band(wsY, f"B{rrow}:{last_col}{rrow}", text, F(13, True, WHITE), EVA_GREEN, L)

    def _y_header(hr):
        for j, h in enumerate(["年度"] + [nm for nm, _cs in YEAR_ITEMS]):
            put(wsY, hr, 2 + j, h, F(9 if j else 10, True, WHITE), EVA_MID, C)

    # 標題
    band(wsY, f"B2:{last_col}2", f"各年度服務項目滿意度　目標達成總覽　({PERIOD_TW_TIGHT})", F(15, True, WHITE), EVA_GREEN, C)
    band(wsY, f"B3:{last_col}3", ("※ 平均 = Σ(分數×人數)/Σ人數(本資料每筆人數=1，以 SUMIFS/COUNTIFS 加權呈現)；"
                                  "回覆人數 ≤ 5 不列計平均(顯示「—」)；2026 起新增合併項目；達標綠/未達標紅。"),
         F(9, False, GREY), EVA_LIGHT2, L)

    # 區段列位(沿用前段提前計算之常數，確保其他頁籤引用之目標值儲存格位置一致)
    SC_HR, SC_R0 = _Y_SC_HR, _Y_SC_R0      # 平均分數：表頭列、資料首列
    CN_HR, CN_R0 = _Y_CN_HR, _Y_CN_R0      # 回覆人數
    TG_HR, TG_R0 = _Y_TG_HR, _Y_TG_R0      # 目標值

    def _y_section(hr, r0, title, value, font, fmt, bg=None):
        _y_band(hr - 1, title)
        _y_header(hr)
        for yi, yr in enumerate(YEAR_ROWS):
            zebra = EVA_LIGHT2 if yi % 2 else WHITE
            put(wsY, r0 + yi, 2, yr, F(11, True, EVA_GREEN), zebra, C)
            for j, (_nm, cs) in enumerate(YEAR_ITEMS):
                put(wsY, r0 + yi, 3 + j, value(r0 + yi, yr, j, cs), font, bg or zebra, C, thin_box, fmt)

    def _y_sum(cs, r, fn):
        return "+".join(f'{fn}{sat_col("L")},"{c}",{sat_col("D")},$B{r})' for c in cs)

    def _y_avg(r, _yr, _j, cs):
        n = _y_sum(cs, r, "COUNTIFS(")
        return f'=IF(({n})<={MIN_N},"—",IFERROR(({_y_sum(cs, r, f"SUMIFS({SCORE},")})/({n}),"—"))'
    _y_section(SC_HR, SC_R0, "一、平均滿意度分數（加權；回覆人數 ≤ 5 顯示「—」）", _y_avg, F(10.5, True), "0.00")
    SC_RN = SC_R0 + len(YEAR_ROWS) - 1
    _y_section(CN_HR, CN_R0, "二、回覆人數（資料照實顯示；供判讀樣本是否足夠）",
               lambda r, _yr, _j, cs: f'=({_y_sum(cs, r, "COUNTIFS(")})', F(10), "#,##0")
    _y_section(TG_HR, TG_R0, "三、目標值（可自行編修；達標綠、未達標紅之比對基準）",
               lambda _r, yr, j, _cs: targets_for(yr, _target_table)[j], F(10.5, True, EVA_GOLD), "0.00", INPUT_FILL)

    # ---- 區段四：合併項目對照(增列清單) ----
    LG_HR = TG_R0 + len(YEAR_ROWS) + 2
    band(wsY, f"B{LG_HR}:{last_col}{LG_HR}", "四、2026 新增合併項目對照（清單）", F(11, True, EVA_GREEN), EVA_LIGHT, L)
    merged = [(nm, cs) for nm, cs in YEAR_ITEMS if len(cs) > 1]
    for mi, (nm, cs) in enumerate(merged):
        r = LG_HR + 1 + mi
        a = wsY.cell(row=r, column=2, value=nm); a.font = F(10, True, EVA_MID); a.alignment = L; a.border = thin_box
        wsY.merge_cells(f"C{r}:{last_col}{r}")
        b = wsY.cell(row=r, column=3, value="＝ " + " ＋ ".join(cs)); b.font = F(10); b.alignment = L; b.border = thin_box

    # ---- 色彩管理：平均分數 vs 目標值(同欄、固定位移) ----
    # 雙向漸層：達標(≥目標)由淺到深【綠】，越高越綠；未達標(<目標)由淺到深【紅】，越低越紅。
    # 不使用黃色等中間色；以「分數−目標」之差距分段，stopIfTrue 由最極端往回判定。
    # ISNUMBER 排除「—」(樣本不足)；目標<>"" 排除未設目標之項目(如 2024/2025 合併項目) → 皆不著色。
    add_target_gradient(wsY, f"C{SC_R0}:{last_col}{SC_RN}", f"C{SC_R0}", f"C{TG_R0}")
    wsY.cell(row=LG_HR + len(merged) + 2, column=2,
        value="提示：上表「平均分數」依「目標值」雙向漸層著色——達標(≥目標)綠、越高越深綠；"
              "未達標(<目標)紅、越低越深紅；無中間色(不出現黃色)。目標留空或樣本不足(「—」)者不著色，"
              "修改目標值即時更新色彩。").font = F(8.5, False, GREY)
    wsY.merge_cells(f"B{LG_HR + len(merged) + 2}:{last_col}{LG_HR + len(merged) + 2}")

    # ============================ 10. 使用說明 / 封面 ============================
    ws0 = new_sheet("使用說明", EVA_GOLD, {"A": 3, "B": 22, "C": 60, "D": 22}, 0)
    band(ws0, "B2:D3", "長榮航空　旅客滿意度互動分析報告", F(20, True, WHITE), EVA_GREEN, C)
    band(ws0, "B4:D4", f"資料期間：{PERIOD_TW}　│　運務管理部 客運運務課 (OMD/PMS)", F(11, True, WHITE), EVA_MID, C)

    def section(r, title, rows, key_font, size, merge=False):
        band(ws0, f"B{r}:D{r}", title, F(12, True, EVA_GREEN), EVA_LIGHT, L)
        if merge:
            _pair(r := r + 1, "類別", "代碼說明", F(10.5, True, WHITE), F(10.5, True, WHITE), EVA_MID, EVA_MID, C, True)
        for r, (k, v) in enumerate(rows, r + 1):
            _pair(r, k, v, key_font, F(size), EVA_LIGHT2, None, L, merge)
        return r + 2

    def _pair(r, k, v, kf, vf, kbg, vbg, align, merge):
        if merge: ws0.merge_cells(f"C{r}:D{r}")
        put(ws0, r, 2, k, kf, kbg, align)
        put(ws0, r, 3, v, vf, vbg, align)
        ws0.cell(row=r, column=4).border = thin_box
        if vbg: ws0.cell(row=r, column=4).fill = fill(vbg)

    r = 6
    r = section(r, "一、資料概況", overview_rows(sat, n_rsn, sat["問卷編號"].nunique(), PERIOD_TW), F(10.5, True), 10.5)
    sheets_desc = [
        ("互動查詢", "★主要工具：左側下拉選單篩選，右側即時顯示平均分數、達標狀態、回覆筆數、滿意占比、分數分布與待改善原因TOP10。"),
        ("年度目標達成", "各年度×服務項目加權平均(Σ分數/Σ人數)，回覆人數≤5不列計；含2026合併項目(臨櫃報到+登機、貴賓室服務)；達標綠/未達標紅。"),
        ("問卷項目總覽", "五大問卷項目之平均分數、回覆人數、滿意/待改善占比與最主要待改善原因一覽；右側可用本頁專屬篩選(含起飛城市、搭機年度/月份等)。"),
        ("交叉分析", "會員卡別 / 艙等 / 機型 / 區域 與問卷項目之平均分數交叉表，色階呈現相對高低；右側可用本頁專屬篩選(含區域)。"),
        ("城市排行", "各起飛城市(含所屬區域) × 問卷項目平均分數，支援標題列排序/篩選；右側可用本頁專屬篩選(含區域，可只看單一區域內各站)。"),
        ("原因解析", "3分以下待改善原因完整29項排名；右側可用本頁專屬篩選(含起飛城市、搭機年度/月份、滿意度項目等)，與互動查詢互不影響。"),
        ("滿意度明細 / 原因明細", "原始整理後資料(公式來源)，可自行樞紐分析；請勿刪除以免公式失效。"),
    ]
    r = section(r, "二、各分頁說明", sheets_desc, F(10.5, True, EVA_MID), 10)
    codes = [
        ("艙等", "商務艙(C)、豪華經濟艙(K)、經濟艙(Y)"),
        ("區域(依起飛城市)", "東北亞=日韓各站；東南亞=泰越星馬菲印柬等站(含德里 DEL)；歐洲/澳洲=AMS/CDG/LHR/MUC/MXP/VIE/BNE；"
                           "北美=LAX/SFO/SEA/YVR/ORD/IAH/JFK/DFW/IAD/YYZ；台灣=TPE/TSA/KHH；中國/香港/澳門=CAN/PEK/PVG/SHA/SZX/XMN/HGH/TFU/CTU/HKG/MFM"),
        ("會員卡別", "CD / CG / CE / GC 為會員卡別代碼；NIL 為非會員或未提供 (實際對應請依公司定義)"),
        ("機型", "321(A321)、333(A330-300)、77A/77B/77M(B777系列)、781/78N/78P(B787系列)"),
        ("填答來源", "EDM(電子報問卷)、Website(官網問卷)"),
        ("分數", "1=非常不滿意，2=不滿意，3=普通，4=滿意，5=非常滿意"),
    ]
    r = section(r, "三、代碼對照", codes, F(10.5, True), 9.5, True) - 1
    ws0.cell(row=r + 1, column=2,
        value="製表：本檔由 Python 自動產生，每月更換來源檔即可重跑。如需新增維度或指標歡迎再提出。").font = F(8.5, False, GREY)
    ws0.merge_cells(f"B{r+1}:D{r+1}")

    # 分頁順序
    # 移除 openpyxl 預設殘留的空白分頁「Sheet」(若存在且未使用)
    del wb["Sheet"]
    order = ["使用說明", "互動查詢", "年度目標達成", "問卷項目總覽", "交叉分析", "城市排行", "原因解析", "滿意度明細", "原因明細", "清單", "目標參照"]
    wb._sheets.sort(key=lambda s: order.index(s.title))

    setup_month_ranges(wb, _month_cells)
    write_month_list(wb, _month_cells, sat)
    fit_columns(wb, REASON_LIST, sat, rsn)
    add_title_logos(wb)
    wb.active = wb.sheetnames.index("互動查詢")
    PROGRESS.stage(-1)
    save_book(wb, OUTPUT_FILE, BIG)
    print("已儲存：", OUTPUT_FILE)



def run_job(conn, env, control=None):
    """於獨立程序中執行 main()，供 GUI 使用；透過 conn 傳回 ("log", 文字)、("progress", (比例, 階段))、
    ("paused"/"writing", 是否)、("done", 錯誤訊息或 None) 或 ("stopped", None)。control 為接收暫停/停止要求的管線。env 為要設定的環境變數，值為 None 表示移除。
    大量資料儲存時會長時間占住整個程序，故不可與介面在同一程序執行，否則畫面會停住。"""
    import gc

    class _Out:
        encoding = "utf-8"

        def write(self, text):
            if text:
                conn.send(("log", text))

        def flush(self):
            pass
    sys.stdout = sys.stderr = _Out()
    sys.argv = ["build_dashboard.py"]
    for key, value in env.items():
        if value is None:
            os.environ.pop(key, None)
        else:
            os.environ[key] = value
    gc.disable()                               # 程序用完即結束，不需回收；處理數百萬個儲存格時可明顯加速
    error = None
    try:
        with report_progress(lambda ratio, stage: conn.send(("progress", (ratio, stage))), control,
                             lambda kind, value: conn.send((kind, value))):
            main()
    except Stopped:
        conn.send(("stopped", None))
        conn.close()
        return
    except SystemExit:
        pass                                   # DATA_ONLY 模式以 sys.exit(0) 結束，視為正常完成
    except (MemoryError, SystemError):         # SystemError：記憶體不足時套件內部可能回報的形式
        error = "記憶體不足，請關閉其他程式後再試一次。"
    except Exception as e:  # noqa
        error = ("記憶體不足，請關閉其他程式後再試一次。" if "can't start new thread" in str(e)
                 else str(e) or e.__class__.__name__)
    conn.send(("done", error))
    conn.close()


if __name__ == "__main__":
    gc.disable()                                    # 一次性程序：大量短命物件會使垃圾回收反覆掃描
    main()
