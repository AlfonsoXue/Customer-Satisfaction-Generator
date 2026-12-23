# -*- coding: utf-8 -*-
"""由 test_gui.py 以獨立程序執行：python gui_driver.py 情境名稱 工作資料夾
開啟真正的視窗，像使用者一樣點按鈕；結果以 JSON 印在最後一行。情境為產生器，yield N 表示讓介面運作 N 毫秒。"""
import json
import os
import sys
import time
import tkinter as tk
import traceback
from tkinter import filedialog, messagebox

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import evakit as kit  # noqa: E402

sys.path.insert(0, str(kit.ROOT))
import customtkinter as ctk  # noqa: E402

RESULT, PROMPTS, ANSWERS = {}, [], []      # PROMPTS=跳出的訊息框；ANSWERS=依序回答(預設「是」)
root = None


def fake_box(kind):
    def _show(title="", message="", **kw):
        PROMPTS.append((kind, title, message))
        return ANSWERS.pop(0) if ANSWERS else True
    return _show


# ============================ 操作工具 ============================
def walk(w=None):
    w = w or root
    yield w
    for c in w.winfo_children():
        yield from walk(c)


def canvas_texts(state=None):
    return [(c, i, c.itemcget(i, "text")) for c in walk() if type(c) is tk.Canvas for i in c.find_all()
            if c.type(i) == "text" and (state is None or c.itemcget(i, "state") != "hidden")]


def texts(w=None):
    return ([x.cget("text") for x in walk(w) if isinstance(x, ctk.CTkLabel) and x.cget("text")]
            + ([t for _, _, t in canvas_texts(True)] if w is None else []))


def shown(text):
    return any(text in t for t in texts())


def button(text, w=None, n=0):
    return [b for b in walk(w) if isinstance(b, ctk.CTkButton) and b.cget("text") == text][n]


def link(text):
    c, i, _ = next(x for x in canvas_texts(True) if x[2] == text)
    x0, y0, x1, y1 = c.bbox(i)
    x, y = (x0 + x1) // 2, (y0 + y1) // 2
    c.event_generate("<Motion>", x=x, y=y)
    c.event_generate("<Button-1>", x=x, y=y)


def later(func):
    """設定面板會等到關閉才返回，故以排程方式點按。"""
    root.after(1, func)
    return 600


def pick(option):
    seg = next(s for s in walk() if isinstance(s, ctk.CTkSegmentedButton) and option in s._value_list)
    seg._buttons_dict[option].invoke()


def panel():
    """開啟中的設定面板(蓋住主畫面的遮罩)；沒有則為 None。"""
    top = [c for c in root.winfo_children() if type(c) is tk.Canvas]
    return top[-1] if len(top) > 1 else None


def entries():
    return [e for e in walk(panel()) if isinstance(e, ctk.CTkEntry)]


def fill(e, value):
    e.delete(0, "end")
    e.insert(0, value)


def busy():
    return button("＋ 新增檔案").cget("state") == "disabled"


def run_buttons():
    """執行區目前看得到的按鈕：{文字: 底色}。"""
    root.update_idletasks()
    return {b.cget("text"): b.cget("fg_color") for b in walk() if isinstance(b, ctk.CTkButton) and b.cget("height") == 44
            and b.winfo_ismapped()}


def start():
    """按下執行鈕；上一次的結果還在時先按「✓ 完成」歸零。"""
    root.update_idletasks()
    names = ("開始產生", "重新產生", "✓ 完成")
    run = next(b for b in walk() if isinstance(b, ctk.CTkButton) and b.cget("text") in names)
    if run.cget("text") == "✓ 完成":
        run.invoke()
    run.invoke()


def add(*files):
    filedialog.askopenfilenames = lambda **k: list(files)
    button("＋ 新增檔案").invoke()


def log_text():
    return next(x for x in walk() if isinstance(x, ctk.CTkTextbox)).get("1.0", "end")


def close():
    root.tk.call(root.protocol("WM_DELETE_WINDOW"))


# ============================ 情境 ============================
def look(d):
    """圖示、頁尾、視窗大小事件。"""
    yield 1200
    hits = []
    root.iconbitmap = lambda *a, **k: hits.append(a)
    root._windows_set_titlebar_icon()                       # 套件在 Windows 會於 0.2 秒後執行的步驟
    RESULT["套件覆蓋圖示"] = bool(hits)
    RESULT["畫面文字"] = texts()
    for size in ("760x570", "1100x800"):
        root.tk.call("wm", "geometry", root._w, size)         # 等同使用者拖曳視窗邊框，不經過套件的 geometry()
        yield 500
        s = root._get_window_scaling()
        RESULT[size] = [root._current_width, root._current_height, round(root.winfo_width() / s), round(root.winfo_height() / s)]
        RESULT[size + " 畫面"] = [c.winfo_width() for c in root.winfo_children() if type(c) is tk.Canvas][0] == root.winfo_width()


def panels(d):
    """設定面板開啟時，不得有獨立或鎖住主視窗的視窗。"""
    yield 800
    for name, opener in (("目標值", lambda: button("設定…", n=0).invoke()), ("清理", lambda: button("設定…", n=1).invoke()),
                         ("關於", lambda: link("關於本程式"))):
        yield later(opener)
        grab = root.grab_current()
        RESULT[name] = {"面板": panel() is not None, "獨立視窗": sum(isinstance(w, tk.Toplevel) for w in walk()),
                        "鎖定": str(grab) if grab else None, "文字": texts(panel())}
        root.withdraw()                                     # 最小化再還原，畫面與面板都要回來
        yield 200
        root.deiconify()
        yield 300
        RESULT[name]["還原"] = bool(root.winfo_viewable()) and panel() is not None
        root.event_generate("<Escape>")
        yield 200
        RESULT[name]["Esc 關閉"] = panel() is None


def target_panel(d):
    yield 800
    yield later(button("設定…", n=0).invoke)
    year, first = entries()[:2]
    RESULT["預設"] = first.get()
    fill(first, "abc")
    button("確定", panel()).invoke()
    RESULT["擋下錯誤值"] = panel() is not None and "1～5" in PROMPTS[-1][2]
    fill(first, "4.6")
    fill(year, "2025")
    RESULT["已改的值不被年度切換蓋掉"] = first.get()
    fill(year, "2026")
    button("確定", panel()).invoke()
    yield 200
    RESULT["提示"] = shown("已自訂 2026")
    yield later(button("設定…", n=0).invoke)
    RESULT["重開"] = entries()[1].get()
    button("還原預設", panel()).invoke()
    RESULT["還原"] = entries()[1].get()
    fill(entries()[0], "2025")
    RESULT["換年度帶入"] = entries()[1].get()
    button("取消", panel()).invoke()
    yield 200
    RESULT["取消後不套用"] = shown("已自訂 2026")


def clean_panel(d):
    yield 800
    pick("一律清理")
    for how in ("取消", "Esc"):
        yield later(button("設定…", n=1).invoke)
        before = [e.get() for e in entries()]
        fill(entries()[1], "5")
        fill(entries()[3], "pw")
        button("取消", panel()).invoke() if how == "取消" else root.event_generate("<Escape>")
        yield 200
        yield later(button("設定…", n=1).invoke)
        RESULT[how] = [e.get() for e in entries()] == before
        root.event_generate("<Escape>")
        yield 200


def feedback(d):
    """以替身取代產生程序，檢查等待期間與結束後的畫面、傳出的設定與防呆提示。"""
    a, b, out = (os.path.join(d, n) for n in ("a.xlsx", "b.xlsx", "o.xlsx"))
    for f in (a, b):
        open(f, "w").write("x")
    calls, hold = [], [True]

    def fake_build(files, out_file, mode, clean, opts, log_cb, targets, progress_cb, control):
        calls.append((files, mode, clean, opts, targets))
        progress_cb(0.5, "建立分析頁籤")
        while hold[0]:
            time.sleep(0.02)
        if len(calls) == 1:
            log_cb("　⚠ 測試提醒\n")
            open(out_file, "w").write("x")
    gui.run_build = fake_build
    filedialog.asksaveasfilename = lambda **k: out
    yield 800
    # ---- 背景照片：有照片紋理，且已淡化 ----
    page = next(c for c in root.winfo_children() if type(c) is tk.Canvas)
    photo = next(page.itemcget(i, "image") for i in page.find_all() if page.type(i) == "image")
    pixels = [root.tk.call(photo, "get", 10, y) for y in range(0, page.winfo_height(), 4)]
    pixels = [tuple(map(int, root.tk.splitlist(p))) for p in pixels]
    RESULT["背景"] = [len(set(pixels)), min(min(p) for p in pixels)]
    # ---- 移除單一檔案 ----
    add(a, b)
    yield 200
    link("✕")
    yield 200
    RESULT["移除後"] = [t for t in texts() if t in ("a.xlsx", "b.xlsx")]
    # ---- 清理設定 ----
    pick("一律清理")
    yield later(button("設定…", n=1).invoke)
    PROMPTS.clear()
    fill(entries()[1], "0")
    button("確定", panel()).invoke()
    RESULT["擋下錯誤標題列"] = panel() is not None and len(PROMPTS) == 1
    fill(entries()[0], "14 26")
    fill(entries()[1], "5")
    button("確定", panel()).invoke()
    yield 200
    # ---- 僅更新但沒有既有檔 ----
    button("變更…").invoke()
    pick("僅更新資料與標題")
    PROMPTS.clear()
    ANSWERS.append(False)
    start()
    RESULT["沒有既有檔"] = ["不存在" in "".join(p[2] for p in PROMPTS), busy(), len(calls)]
    # ---- 等待期間 ----
    pick("重建所有頁籤")
    start()

    def ring():
        i = next(i for i in page.find_all() if page.type(i) == "arc")
        return page.itemcget(i, "state") != "hidden", page.itemcget(i, "start")
    yield 500
    seen = [ring()]
    RESULT["估算中"] = shown("正在估算剩餘時間")
    yield 300
    seen.append(ring())
    RESULT["轉圈"] = all(on for on, _ in seen) and seen[0][1] != seen[1][1]
    for _ in range(100):
        yield 100
        if shown("約剩 "):
            break
    RESULT["剩餘時間"] = shown("約剩 ")
    hold[0] = False
    while busy():
        yield 50
    yield 500
    RESULT["結束後"] = [shown("提醒（⚠）"), shown("收合處理記錄"), ring()[0]]
    files, mode, clean, opts, targets = calls[0]
    RESULT["傳出的設定"] = [[os.path.basename(f) for f in files], mode, clean, opts["keep"], opts["header"], targets]
    # ---- 引擎沒有報錯，但檔案不存在 ----
    os.remove(out)
    start()
    while busy():
        yield 50
    yield 500
    RESULT["沒有輸出檔"] = [shown("未完成"), shown("開啟所在資料夾")]


def run_states(d):
    """執行鈕各狀態、暫停、停止；使用真正的背景程序。"""
    big, bad, out = (os.path.join(d, n) for n in ("big.xlsx", "bad.xlsx", "o.xlsx"))
    kit.write_export(big, kit.random_surveys(1, 9000))
    open(bad, "w").write("x")
    open(out, "w").write("原本的報表")
    filedialog.asksaveasfilename = lambda **k: out
    yield 800
    percent = lambda: next((int(t.split("%")[0].split("（")[-1].split(" ")[-1]) for t in texts() if "%" in t), 0)

    def until(cond, limit=60):
        t0 = time.monotonic()
        while not cond():
            assert time.monotonic() - t0 < limit, (texts(), run_buttons())
            yield 30
    RESULT["閒置"] = run_buttons()
    add(big)
    button("變更…").invoke()
    # ---- 暫停 → 繼續 → 停止 ----
    start()
    yield 100
    RESULT["執行中"] = run_buttons()
    yield from until(lambda: percent() >= 5)
    button("暫停").invoke()
    yield from until(lambda: shown("已暫停"))
    yield 2500                                               # 動畫追上目前進度
    first = [t for t in texts() if "已暫停" in t or "已用" in t]
    yield 1500
    later_ = [t for t in texts() if "已暫停" in t or "已用" in t]
    RESULT["暫停時不動"] = first == later_ or [first, later_]
    RESULT["暫停"] = run_buttons()
    at = percent()
    button("繼續").invoke()
    yield from until(lambda: percent() > at)
    t0 = time.monotonic()
    button("停止").invoke()
    yield 80
    RESULT["停止中"] = shown("正在停止")
    yield from until(lambda: not busy())
    RESULT["停止耗時"] = time.monotonic() - t0
    yield 200
    RESULT["已停止"] = [run_buttons(), shown("已停止"), open(out).read(), "[錯誤]" in log_text()]
    # ---- 暫停中也能停止 ----
    start()
    yield from until(lambda: percent() >= 3)
    button("暫停").invoke()
    yield from until(lambda: shown("已暫停"))
    button("停止").invoke()
    yield from until(lambda: not busy())
    RESULT["暫停中停止"] = open(out).read()
    # ---- 完成 → 按 ✓ 歸零 ----
    start()
    yield from until(lambda: not busy())
    yield 300
    RESULT["完成"] = [run_buttons(), shown("✓ 匯出完成"), shown("開啟所在資料夾"), os.path.getsize(out) > 10000]
    button("✓ 完成").invoke()
    yield 200
    page = next(c for c in root.winfo_children() if type(c) is tk.Canvas)
    lines = [page.itemcget(i, "state") for i in page.find_all() if page.type(i) == "line"]
    RESULT["歸零"] = [run_buttons(), shown("就緒"), shown("開啟所在資料夾"), busy(), lines.count("normal")]
    # ---- 完成後換檔案也會歸零；失敗 → 重新產生 ----
    start()
    yield from until(lambda: not busy())
    button("清空").invoke()
    yield 200
    RESULT["換檔歸零"] = [list(run_buttons()), shown("就緒")]
    add(bad)
    start()
    yield from until(lambda: not busy())
    yield 200
    RESULT["失敗"] = [run_buttons(), shown("未完成")]
    button("清空").invoke()
    add(big)
    start()                                                  # 直接按「重新產生」
    yield 100
    RESULT["重新產生"] = busy()
    button("停止").invoke()
    yield from until(lambda: not busy())


def run_full(d):
    """完整流程：產生 → 更新 → 失敗；全程以主畫面顯示結果，不跳出訊息框。"""
    a, b, bad, out = (os.path.join(d, n) for n in ("a.xlsx", "b.xlsx", "bad.xlsx", "報表.xlsx"))
    kit.write_export(a, kit.random_surveys(1, 500))
    kit.write_export(b, kit.random_surveys(501, 60, 2, months=(6,)))
    open(bad, "w").write("x")
    asked = []
    filedialog.asksaveasfilename = lambda **k: asked.append(k.get("confirmoverwrite", True)) or out
    yield 800
    start()
    RESULT["未選檔"] = PROMPTS[-1][2] if PROMPTS else ""
    add(a)
    add(a)
    yield 200
    RESULT["重複檔案略過"] = shown("已選 1 個檔案")
    yield later(button("設定…", n=0).invoke)
    fill(entries()[0], "2026")                              # 預設為電腦目前年度，固定後結果才不隨執行日期改變
    fill(entries()[1], "4.6")
    button("確定", panel()).invoke()
    yield 200
    button("變更…").invoke()
    PROMPTS.clear()
    start()
    yield 300
    RESULT["執行中"] = busy() and button("設定…").cget("state") == "disabled"
    ANSWERS.append(False)
    close()
    RESULT["關閉前詢問"] = [p[1] for p in PROMPTS]
    PROMPTS.clear()
    beats, ratios, t0 = [time.monotonic()], [], time.monotonic()
    while busy():
        assert time.monotonic() - t0 < 120
        ratios += [int(t.split("… ")[1][:-1]) for t in texts() if "… " in t and t.endswith("%")]
        RESULT["顯示已用時間"] = RESULT.get("顯示已用時間") or shown("已用 ")
        yield 40
        beats.append(time.monotonic())
    yield 500
    RESULT["最長停頓"] = max(y - x for x, y in zip(beats, beats[1:]))
    RESULT["進度"] = ratios
    RESULT["完成"] = [shown("匯出完成"), shown("共用 "), os.path.exists(out), [p[1] for p in PROMPTS]]
    opened = []
    gui.open_folder = lambda p: opened.append(p) or True
    link("開啟所在資料夾")
    RESULT["開啟資料夾"] = opened == [out]
    # ---- 僅更新 ----
    button("清空").invoke()
    add(b)
    pick("僅更新資料與標題")
    button("變更…").invoke()
    RESULT["選檔時詢問覆蓋"] = asked
    PROMPTS.clear()
    start()
    RESULT["提醒目標值不套用"] = [p[2] for p in PROMPTS]
    while busy():
        yield 50
    yield 500
    RESULT["更新記錄"] = "增量更新" in log_text()
    # ---- 失敗 ----
    PROMPTS.clear()
    button("清空").invoke()
    add(bad)
    pick("重建所有頁籤")
    PROMPTS.clear()
    start()
    while busy():
        yield 50
    yield 500
    RESULT["失敗"] = [shown("未完成"), shown("開啟所在資料夾"), "[錯誤]" in log_text(), [p[1] for p in PROMPTS]]
    close()
    RESULT["閒置時直接關閉"] = PROMPTS == []


if __name__ == "__main__":
    for box in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel"):
        setattr(messagebox, box, fake_box(box))
    gui = kit.load_module(kit.GUI, "eva_gui")
    Real = ctk.CTk

    class Window(Real):
        def __init__(self, *a, **k):
            global root
            super().__init__(*a, **k)
            root = self
            steps = globals()[sys.argv[1]](sys.argv[2])

            def _next():
                try:
                    root.after(next(steps), _next)
                except StopIteration:
                    root.quit()
                except tk.TclError as e:
                    if "destroyed" not in str(e):
                        raise
                except Exception:
                    RESULT["例外"] = traceback.format_exc()
                    root.quit()
            self.after(100, _next)
    ctk.CTk = Window

    def checked_build(files, out, mode, clean, opts, *a, _real=gui.run_build):
        return _real(files, out, mode, clean, {**opts, "save": False}, *a)     # 絕不寫入公司網路資料夾
    gui.run_build = checked_build
    gui.launch()
    print("\n" + json.dumps(RESULT, ensure_ascii=False))
