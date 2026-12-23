# -*- coding: utf-8 -*-
"""與畫面無關的部分：檔案資訊、在背景程序執行引擎、暫停/停止、開啟資料夾。不匯入任何介面套件。"""
import json
import multiprocessing
import os
import subprocess
import sys
import threading
import time


def app_dir():
    """程式所在資料夾(打包成 exe 後為 exe 所在目錄；否則為主程式目錄)。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def file_info(path):
    """取得單一輸入檔的顯示資訊(不複製、不建立資料夾)。"""
    p = os.path.abspath(path)
    st = os.stat(p)
    return {"name": os.path.basename(p), "size": st.st_size, "mtime": st.st_mtime, "path": p}


class RunStopped(Exception):
    """使用者按下停止，產生程序已結束。"""


class RunControl:
    """暫停、繼續或停止進行中的產生程序。要求由背景程序在安全點處理，不會中斷寫檔。"""
    FORCE_AFTER = 20                              # 要求停止後逾此秒數仍無回應(如卡在開啟檔案)才強制結束

    def __init__(self):
        self._lock, self._pipe, self._waiting = threading.Lock(), None, []
        self.paused, self.writing, self.stop_at = False, False, None

    def _send(self, want):
        with self._lock:
            if self._pipe is None:
                self._waiting.append(want)        # 程序尚未啟動 → 啟動後補送
                return
            try:
                self._pipe.send(want)
            except OSError:                       # 程序已結束
                pass

    def attach(self, pipe):
        with self._lock:
            self._pipe = pipe
            for want in self._waiting:
                pipe.send(want)

    def pause(self):
        self._send("pause")

    def resume(self):
        self._send("resume")

    def stop(self):
        self.stop_at = time.monotonic()
        self._send("stop")

    def overdue(self):
        return self.stop_at is not None and not self.writing and time.monotonic() - self.stop_at > self.FORCE_AFTER


def modified_time(path):
    """檔案的最後修改時間；檔案不存在或連不上時為 None。"""
    try:
        return os.path.getmtime(path)
    except OSError:
        return None


def check_output(path):
    """開始前先確認匯出位置可用，避免處理完才發現無法存檔。只檢查，不建立也不改動任何檔案。"""
    folder = os.path.dirname(os.path.abspath(path))
    if not os.path.isdir(folder):
        raise RuntimeError(f"找不到匯出資料夾：{folder}\n請確認已連上公司網路，或到「確認設定」變更匯出檔的位置。")
    if os.path.exists(path):
        try:
            with open(path, "r+b"):
                pass
        except OSError:
            raise RuntimeError(f"無法寫入匯出檔：{path}\n可能有人正以 Excel 開啟，或您沒有寫入權限。"
                               "請關閉檔案後再試，或變更匯出檔的位置。") from None


def run_build(input_files, output_file, update_mode, clean="auto", clean_opts=None, log_cb=lambda s: None,
              targets=None, progress_cb=lambda ratio, stage: None, control=None):
    """在獨立程序中執行建表引擎，等待完成；失敗時丟出 RuntimeError。全程不佔用介面，畫面可持續更新。
    clean：清理模式 'auto'(自動偵測)、'force'(一律清理)、'off'(不清理)。
    clean_opts: {'keep', 'header', 'qcol', 'subitems', 'password', 'save', 'savedir'}
    targets：自訂目標值 {年度: [各項目目標值]}(順序同引擎 YEAR_ITEMS；未列出的年度不變)；None=使用引擎預設。
    progress_cb(整體比例 0~1, 階段名稱)：進度回報。
    control(RunControl)：供介面暫停或停止；停止時丟出 RunStopped。"""
    check_output(output_file)
    import build_dashboard                       # 載入較久，按下開始後才匯入
    o = clean_opts or {}
    env = {                                      # 只傳給子程序，密碼不會留在本程式的環境變數；None=移除該變數
        "EVA_INPUT_FILES": os.pathsep.join(os.path.abspath(p) for p in input_files),
        "EVA_OUTPUT_FILE": os.path.abspath(output_file),
        "EVA_UPDATE_MODE": update_mode,
        "EVA_CLEAN": {"auto": "auto", "force": "1", "off": "0"}[clean],
        "EVA_CLEAN_KEEP": str(o.get("keep", "")).strip() or "14 16 17 18 26",
        "EVA_CLEAN_HEADER": str(o.get("header", "")).strip() or "3",
        "EVA_CLEAN_QCOL": str(o.get("qcol", "")).strip() or "題號",
        "EVA_CLEAN_SUBITEMS": "1" if o.get("subitems") else "0",
        "EVA_CLEAN_SAVE": "1" if o.get("save", True) else "0",
        "EVA_CLEAN_SAVE_DIR": str(o.get("savedir") or "").strip() or None,
        "EVA_FILE_PASSWORD": str(o.get("password") or "") or None,
        "EVA_TARGETS": json.dumps(targets) if targets else None,
        "EVA_REBUILD": None,
        "EVA_DB_ROOT": None,
    }
    ctx = multiprocessing.get_context("spawn")
    receiver, sender = ctx.Pipe(duplex=False)
    control = control or RunControl()
    orders, order_pipe = ctx.Pipe(duplex=False)
    proc = ctx.Process(target=build_dashboard.run_job, args=(sender, env, orders), daemon=True)   # 關閉視窗時一併結束
    proc.start()
    sender.close()
    orders.close()
    control.attach(order_pipe)
    error = "產生程序意外中止，可能是記憶體不足。請關閉其他程式後再試一次。"
    try:
        while True:
            while not receiver.poll(0.5):
                if control.overdue():
                    proc.terminate()
                    raise RunStopped
            kind, value = receiver.recv()
            if kind == "stopped":
                proc.join()
                raise RunStopped
            if kind in ("paused", "writing"):
                setattr(control, kind, value)
            elif kind == "log":
                log_cb(value)
            elif kind == "progress":
                progress_cb(*value)
            else:
                error = value
                break
    except EOFError:                             # 子程序未回報結果就結束
        pass
    except BrokenPipeError:                      # Windows：同上，由 poll() 發現
        pass
    proc.join()
    if error:
        raise RuntimeError(error)


def open_folder(path):
    """開啟匯出檔所在資料夾(多重後援，提高可靠度)；成功回傳 True。"""
    p = os.path.normpath(os.path.abspath(path))
    folder = p if os.path.isdir(p) else os.path.dirname(p)
    if not os.path.isdir(folder):
        return False
    if sys.platform.startswith("win"):
        methods = [
            lambda: os.startfile(folder),                              # type: ignore[attr-defined]
            lambda: subprocess.Popen(["explorer", folder]),
            lambda: subprocess.Popen(f'explorer "{folder}"'),
        ]
    elif sys.platform == "darwin":
        methods = [lambda: subprocess.Popen(["open", folder])]
    else:
        methods = [lambda: subprocess.Popen(["xdg-open", folder])]
    for m in methods:
        try:
            m()
            return True
        except Exception:
            continue
    return False


def format_size(n):
    n = float(n)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return (f"{int(n)} {unit}" if unit == "B" else f"{n:,.1f} {unit}")
        n /= 1024.0


def format_duration(sec):
    """秒數轉為易讀文字；較長的時間以 5 秒為單位，避免數字一直跳動。"""
    sec = int(sec)
    if sec >= 60:
        sec = round(sec / 5) * 5
    m, r = divmod(sec, 60)
    return f"{m} 分 {r} 秒" if m and r else f"{m} 分鐘" if m else f"{r} 秒"
