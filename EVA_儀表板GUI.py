# -*- coding: utf-8 -*-
"""
長榮航空 旅客滿意度互動儀表板 — 圖形介面前端 (GUI Front-End)
EVA Air Passenger Satisfaction Dashboard — Desktop UI
------------------------------------------------------------------------
特色：
  • 自選「匯入檔案(可多選)」與「匯出路徑」；直接讀取所選檔，全程不複製、不建立任何資料夾。
  • 兩種產生模式：FULL(重建所有頁籤) / DATA_ONLY(以匯出檔為基準增量併入新資料、重複問卷略過、保留人工維護)。
  • 可用 PyInstaller 打包成「單機免安裝」執行檔(.exe)，附 build_exe.bat。

本檔與 build_dashboard.py 需放在同一資料夾(打包時一併納入)。
GUI 以獨立的背景程序執行 build_dashboard，打包後的電腦【免裝 Python】。
"""
import json
import os
import sys

APP_TITLE = "旅客滿意度互動儀表板產生器"
APP_SUBTITLE = "EVA AIR  Passenger Satisfaction Interactive Dashboard Builder"
APP_VER = "v3.7.0"
APP_DATE = "2026-12-23"       # 最後更新日；發布新版時與 APP_VER 一併更新
APP_DEPT = "運航管理部客運運務課"

# EVA 品牌色
EVA_MID   = "#007A30"   # 較深綠(進度填滿 / 按鈕滑過)
UIFONT = "Microsoft JhengHei UI"

# EVA 地球圖標(去背方形 PNG，base64 內嵌；供視窗/工作列圖示，與 exe 的 eva.ico 一致)
EVA_ICON_B64 = (
    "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"
    "gg=="
)

# EVA AIR 標題列 logo(綠色，透明底 PNG；置於標題右側，銀灰底上清晰可見)
EVA_LOGO_HDR_B64 = (
    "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"
)

# ============================ 核心邏輯(不依賴 tkinter，方便測試) ============================
def app_dir():
    """程式所在資料夾(打包成 exe 後為 exe 所在目錄；否則為本檔目錄)。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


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
        import threading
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
        import time
        self.stop_at = time.monotonic()
        self._send("stop")

    def overdue(self):
        import time
        return self.stop_at is not None and not self.writing and time.monotonic() - self.stop_at > self.FORCE_AFTER


def run_build(input_files, output_file, update_mode, clean="auto", clean_opts=None, log_cb=lambda s: None,
              targets=None, progress_cb=lambda ratio, stage: None, control=None):
    """在獨立程序中執行建表引擎，等待完成；失敗時丟出 RuntimeError。全程不佔用介面，畫面可持續更新。
    clean：清理模式 'auto'(自動偵測)、'force'(一律清理)、'off'(不清理)。
    clean_opts: {'keep', 'header', 'qcol', 'subitems', 'password', 'save', 'savedir'}
    targets：自訂目標值 {年度: [各項目目標值]}(順序同引擎 YEAR_ITEMS；未列出的年度不變)；None=使用引擎預設。
    progress_cb(整體比例 0~1, 階段名稱)：進度回報。
    control(RunControl)：供介面暫停或停止；停止時丟出 RunStopped。"""
    import multiprocessing
    import build_dashboard                       # 與本檔同資料夾；打包時一併納入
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
    import subprocess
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


def _fmt_size(n):
    n = float(n)
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return (f"{int(n)} {unit}" if unit == "B" else f"{n:,.1f} {unit}")
        n /= 1024.0


# 主畫面背景照片(JPEG)；以浮水印方式淡化顯示，濃淡由 WATERMARK_OPACITY 調整(0=看不見、1=原圖)
WATERMARK_OPACITY = 0.20
CARD_OPACITY = 0.70            # 卡片白底的不透明度；越小越能看見背景照片
BACKGROUND_B64 = (
    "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"
    "oiic+PLO+9Xh99TkSoa3YzsHV22Xl6Hz+/5dKOdA6uHPgcZeNcenu6dTr6+XHeeOz1uzli3FlkLr8+p1dpo836TW3PkZu8Hfm1OZzzmvS5GPkc"
    "/RgeQ9l8z1PX53kslPa5XgfSy7nhy4Z1yceypLCcoPMeQ+rYO8fPez1Ovs3e412x59MLxXuvlG8+syvIZFntN74v2mNcY8zHprr89aDD8j7man"
    "yT0XuMXU5ZfR389eB6u3S9sehyfL+lk9j19mu5dM947Z6zvmBmy8sPLHmt5khqdviV837snq78vTej0+44deMqWCzjo99o/V5OI9XkCggKioil"
    "iiKIo6zlXFyEoAAFgKSkRQAAAEXlw7Mb7qeL38tFvcYyCU5SwvHkdu/0G+49SMW2U6evnwHCyuvh2dWp18OfDeeO01mzlgxQAABErirD69hbOv"
    "tFxfmP1TxfTGm1291e8Z/uvJet5bz8PMxc78Xt/E7LePY7HxDN9+ws2ajq5nOwWQcfl/1Oanyrh9G0e5y9dpN3zvD5x9I+Wam87vN8tZ9f6Txn"
    "s+ejr8nL69p9id9Q1+j9W0+d+g9Jxs7MLM6M6+W7HX43bPo/a+J9niZWv2Pic32l8nmG/YuVLcPMh19sqzEysKzNNYbPT7fWejzY49fiihLKSw"
    "KqCUAADiKAAWUCAAAAAABRLB29Xby69yXye2wBQIcuPEy97pN1w6wmbyB0ceXEnHlwrh19vVvPVw58NRs9ZspV4+cj0s1e0gJSUa/YeW1neZnh"
    "stPXvOZS7h1dyxYMHNGqzu+jp7uB8l7vR4HfHnd9pvUZetycXL5b0mj3XzzefdZnjcqT3WR4j281Jy1suxceYvGk8R7ZZ816fp2r3nW+p1+wxq"
    "fMPp/ynWd126Tnues9H5z0nLfXy1WkT2DQZ5sHHnNY2g9Na87tsyI+b/SPI6nl9ji5nTPstjgZ3Lejy/NcdZ9vfIb2XZSzOnT3Sxr9hideOvHv"
    "+eAAAEJZUURRFHBSxQAACBRRFSxRKAAQlDt6u7l25cpfL6wUUs1W1jU52TTL3Gp23DqlmbQY8sqcOfA6+vs6t56+PLhqctlrNlLMfIZdfaqzyn"
    "q8SyZnHlE8r6vyu54fYa7Zdcd2RqNzme0zMbK5dOvUbLwVe/7vDZUnr557aLmOVXiSOjHz1dfZYab5x9a8z0z5XlvdJZ6L2PmvS87fBe8+W1vs"
    "zyGTZ7Hd+A95L2S6XN3LXbBavE5eY9Lys8JrfpvXZqN30d0uo8F9H+b9M5ebpNxc+xz8PM5dNXm+W4Weynm842wmuGFnrOjusjxum99puuNJ7L"
    "zvpMs0uNxYTHyenpjVD6HzAoKhYiiKIoiwA4hQIsFlAAAAAAAgAUnd1d3Hvzsvl9bq6cWtrQ40lpTO2us2XDosZqymPxsqcOXE4dPZw3OpeOs8"
    "thr9hKGLFEVZANfn08Nj/QHSfKfSes6U55XX289dHy36l8z64deVrt42/qfIe3572ll5785s/DZu8e6vi8uX1DA2E1FE42nT3Bfmv0nF1Pm/T7"
    "vTbx1+0896DGu/yPrvELwyPNYvTHtvSeA95z1lHnM69FNBn2bFx5RNdsR5Xl6i6YeZLl4fRew812xx9F531WXodVttFjpx2Hh8nePdvG+yzY4p"
    "ecLbgZ1TDyuUOrnrtlc6UfR+YGoAAAAFARUcAoAAAApFRKAAEpEVQsTv6O/j6eV48vN6bxsLeIoWpTZbDB2Hn6QTViJ0SWuPHn1nDr7erc6+PL"
    "jrPLYYGfmkuQUBFhDWGzmvz65OUicoJpN3K8tovo11nwXrc2S9llzfkztvp54m0120zPX7bA2HLpiee9D84s93sPC5Ce54+I9tNWVLLYEpfLeo"
    "WfLsH65pek0Xr8DZYZPiPb+LXVZmmx949F7jwXus3uxsrxOde0eVzU3t12xanDnxTV5OXS6zZ9Z8uex0nXGT7PznocXG8z6r5nb7XK8Ltrn3CX"
    "HQJHDlK1XXkdH0PmSm8RRFgAFAAAcAoBURRKFlJCyxZRUSgAURYO7p7fP6ryl4egClrjZZevu836U2mdh5fn6BNFkmPOXHThLK6+rt69Z6+HKa"
    "nPOws7NaDfahMzM6e5S+WPUToyDj5D13kNTAy/LZGsesy/CbGX6Bk4Odz24zzdelazYR2TlKXhYxdXvpqeL7vYLMHOjOun5F9g+U9Y68rp1na/"
    "QfFez5Xs8x6jxsvfm+NydZ9xneC9BLvpcXOshjZVBF1O1h4fzv1ubz431c7cu35l9L+fauuzcLn05+g9h5X1fLeFrs7xR7rI8R3WexmPk53Lxq"
    "SUT5v9Jmp8s9Hue7Uze3r7MaMDYLOPKJg4uZhe75wdOQUAAAQVBUHEBRFEoAFEUcXIsoAABCUTu6+7zeuU491x+2uePkcpcPYY3M4dvHkbjKx8"
    "jz9QgcY6Bpw48uFcOvu6NZ48TU7M3Czc2UiyC6na0485Th5H1+r3n552b7XdcaDf6T1U36zMws3jrp+cfSPlm87jI0GBqe42fh/W4ekLnaeQzb"
    "PRNZnR2rFlkMTT+jtml23ZYnlPWarTwPR6DXdec9x5L2PPWw0+41ONeWzfIZnXHstj4f0mXpTBx0zXntjZsHHlK6e5Wk1PsFzqdusuL80+p+F3"
    "nze71281PXZWHmct+PzfO4vTPuc/wnost9ZrJrZzEzIJVw8wrA55csx8DZa31+COTtw4uQ4qIAAAADiNAFIAAACglAACCcOV55WJtPP3w3f0Tv"
    "SzprM7ulhZKSjlLLu+/o7fP05QLx5cI6TjpOHLjZ18Ozq1OPCzU7c3Dzc2FygpKIsJYKkOnqzFcO1I6/l31XU9M+D1nv/P8ARg+48r6/nNtZcb"
    "+cceev7c9r3ebzY9b6Tzvoue3R3+Bj308jm2egavYS9ilSwxu7mOWBnQ+Q7D3OD25+W9jpvRZbTXbDCx0+e7LzmR257/eeO9hhvevs0uOm6eOz"
    "mfRNRs17EsdePlq6u6F8LpPpmn658l7XT7/M2Pm/S+WmtZk+c7+mPZ7vzfpOekrOoSzhrNrq/V44PR5QAAAAAAOA2ACAAgAKALc3ivTz139PG+"
    "fU5S412bLAzuffq6ezp305UtWUAsC8uHOa3vKXz9KB19vCOipXHhy46cOrs69Z6xqd2XiZWbbMOMxKCkgTBzvIWep7/B5tnr3msyXczq7ZZOSp"
    "bC8KLZTwGo+q4nTPzDL9dj2bDda/Yc9Pln1P5rrONO7X7m59j4z3GGbg52mxu7L55n6nu3j86PQzlJrjaSEt5dfNJ8z6/qPT0nzj21y4ytFvdX"
    "L877Orp653ntvFe05s3R7zxsu9z/C5Nnt+PlvVZ1HDkWot1W0leBwPp3VvOo3vR3Yp16s3EvAut2Wv7+bqHq8QEFAAAAAcBsEBRZAQEAKHHhHk"
    "68eRiqQsq9+biZXL0dPV2cOvSkKUladdxr9j1JhbTq7pd+OHWpcnXz6zrhXDhz4acOrs6t54w1O/KxcrFeO9jTFyohrdj5mz0vLhzWeM9l5HWf"
    "HZ2Jl9sszR73D22wxMrl0nm/RfN9Z9vneEyD3TxeyX0MrNi0hDlIHmPTLPFaP6n16z431Hb2S89Zs8CX5blY+f3z1ei8/6rE9XK5dPEbTx3b0x"
    "7fO8D3R9BS43GozkyFDjS6PTe0anlN/myL472Ok1PC8s7X9M+j9j5j03PWv8z6r5tZ7LJ8JtrPe8uvnz3Z5zPraOvsKhWn25GHmY3Xjhj2fPAi"
    "iKIoiwAA4K0ioiiKItON5zOuJbJZwzeErydFlgoBcrJ6O/l6OjhZ16U410ZWo245cUoI7ervmt7E8/W2WSdfZwOrjeOk6+zhp19fPhvPCWJkZG"
    "PkZpWaCEFsVPO+iany6/UOjc+R+r3vdLlZfX2YvD5d9S+YdcdWFn4m2V6fzHssX0ZOWvKctbpN493l+J7Y972+I9vNOPLWS7C42WcbRIhga/fr"
    "PEb3diiX5pi+p1Xo56Xf6L1eHq+fV28+nhJiavpj1WR4veSe/TljceO2ab1rMtcgS3EybWLk2HD5l9RwtZ+Z+j2GVubPJx8jnr5vya3tjdev8A"
    "Fe353MGNzjz4jo7+vpz1w93zQQACKIoiiKOAoAcl424/LXb18Lw3ssnGxuPbMwOmb585g90vVnea9NbxsOdWLSxmd3V28/Tik675dnWJyhaBZR"
    "39GVnW3WcOlvCk6+3qTrllcOPPhpw6+fXrPCWamVkY/fjSmQAAWcRRykKgINFvLZ5LT/RmnzP2m34nMZvh/Neu8l355M7uo9D7LzPpuO3ivaeE"
    "rjl+Xax7PZeI9Nm+mXhnfJ47ZXO/46zPXu48+MsCdXDIg5KvgNP9S1vWfOfTd2zk3Hb09mL846thrO2M7YaL0WXrOnvxee9fsPBZGs++eM9DLs"
    "Dqmu2rUIaDR+7lnjvTZnGTnJgNbGY2SjhhZ1zrFe/5nFVkURRFEURRFHAWrx6eeu/o43z6lszaFcNN3Z6d+Tu+7l06OXd0LpO+Xt55UZtlCyXY"
    "c+HLl6cWy9t0CwUKrUJuMrA2GdbVZw6LC3p7uk6+PKWcePLhpw6uzr1nhLLMvu6O/NtxtIejdfZAhQcfKer8TqZGx8Dn7z7fN+e5Ev0K6ra41D"
    "Um1uNkFUSyHLp7KanX+ltmv2JLPEe31Wp867/Q9PTnqvY+a9bjW1hjfyjLx725591W5zPc9vR38+mv7dFqNT398Rlx6ua/YSw5LxthFho9R7Oa"
    "z849Tv8Agc+HJL8r47HH7YyPbeT9bzud5L1vi2uew8Vkbz7raeR9dz0ms156JrM07qSiGJlWazr+Pb1+35vFZvACwLAsCwAcQvHo7ery9KlxqK"
    "jqwdhiOms2fHFm/Z3owuTY6/odOa9XZrFCKRYTWyl48/Tj8o7aqwrr5rww9riGRrNnxGfgbDGtkl49BC9Pd0nHhy42Thy4adfDn16zwFmX3dHf"
    "m9WDs0KGP5P2fVXPlKTxns/F7z5XLxdh2zq9vq/R4evzcLN49OPzz6J8x6Z2GZ5iaz7HJ8ZvM326zntfOY1nrJoso2Tp74ilnLiEoqD511fS+n"
    "efmno9t3p35PX2435PynsfI98Ye0wNknsdtrtlx3p9Rs/C6z7fL8Dm2e+7dHvcbjX4puWHmCotxu8mvy+4PK+q6a+Zcvcavpnt9Rqdri6jw30T"
    "5zqZ2XpPQ2ezcOfPolRxFmL0ZOP7PncVdOQAAAAAHBZb1dXZw8nWWzJYjnz6ZN8urnzlnDF18ZnD2OJO3l9th5nTgowLE5TlNbDr7OvHp6UvbV"
    "1W07IxMjlxrlIl5QGy1u1xrMscelgXoyMZJxs04cefXXDq58dY66VmdvV25qVKAUkSVejuGlxfTK8BuPTExsomuPzX6X80688Jy59ZPTeY9nyv"
    "o+HPhy35TyvrvHdeew54nTW2+g/P/f8APXLBz/OZ1sM3yXPWPXvG7trbOfCWKiKDiOnUb5Z47n65WBnmWr8B9E+c9c8M3HzdT2O11mz470fkfY"
    "eD6Z2OT5vcV7TZa/Yc9YWRo8C59jPH+glz3LjNAWcQ816a2fPt/wCj42dXdw5S9fb5X1NROcdGJmYfr8IdfOAAlLFEURR//8QANBAAAgIBAgMH"
    "BAIDAAICAwAAAgMBBAAFERASIBMhMDEyM0EUIiM0JFAVQGAlQjVwQ0Ww/9oACAEBAAEFAv8A+gCtMmbKjV55f/Se2+ArFe/8moGYzT4xiGqzf/"
    "6PWG+CMRwV+x0MqqZh0DHCE1//AEXESUgqB6E99jvzfpmN8OkosOm0M8p/76BksRUBgHp5jhQYdIrksEduO/BH7HDbhv0msDg9PGcZXcrN/wDu"
    "xXvkDEZW9GTETh0lHh0mjnKXMK4jrr/sdXf1MrqZh0JjDWxeb/8AbRG+AvbjW9HQwYnJVkhtm3f0V/2PB36mU1Mw6bAydxn/ALIQ3wY26K/tcI"
    "yMPznNs2yRzbjXj8/+iQCUHRCcZXav/r4jfBVnl01/Z4xGF6pyeM5tk4j3vF2zvzfpYhbMOjhrYv8A6sQ3yB260ezxjC9U5PD4nJzbEe7x3/09"
    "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"
    "IAAwAAABD77777rLLIIIJ/7zzx3HHE0EE0nzzzzzzzzzzzzzzzX8888/77/wD/APvvvvvvjz/vqMccffffffffffsssogggtPPLPffeYQTTVvP"
    "PPPf/wD/AP8A/wD/APvyyyyyyCDDDDDDDDDDDDHDDDDHBBBBBBBBBBBBBRhBCCCCCef99999xhFJ98ee6/8A/wD6oEEEIII444x457wwzx7r7L"
    "zzrPPf+888888MMMMMMMME0EEEEEExjPOf/nHEEEV977GE446EHP8A/wDGjjjjsc88888888wwzz333zz/AH31999tNNPX/wD/AH/9rPP85DDD"
    "DM8//bQRTff/AL/207rHHEINpb4IbLLP31+89/8A/wD/AP8A/wD/AP8A/wD/APvPPvPPPPP8cMsMPHHHHPPPHX/nHHwEEEEU1/7/AORxxxy2AP"
    "eDCLz39/PPf/8A++//AP8A3/8A/wD/AP8A/wDvDDLK03333303/bDb/wD/AP8A/wD/AP8A+1//AP8ATTfefPPusMP/ADwysMMvP803f/8A/wD/"
    "AP8A999997yyyyy6yyy22AAAAyyyyyyyx19999//AP8A/wD/AP8Atj9/33/33777qPwWMc8f/wD6nf7zzj951888B3lCCeyyyyyiCCyCC/8Av/"
    "vzv/vvvjjjQQUccccdcccTHNvvvvvvupxsn/vvt98es4zXffcMJTDDMdPPPPGuMMNOMMDgjjjjjjjjjjjjjjjjgj/ojjCAQQQUcNqvsssjPN/f"
    "vp//AP8A+GP995pAA6w3/wD/APXfPPOfvPPPPPPdvPPM8888888888881PDDDDzwjIwAAAQwwj49z77/AP8A/wD/AP8AvrMYQBEMBDd/f+9ORX"
    "srwAAAAA//AP8A/wD/AP8A/wD/AH3333//AP8A/wD/APvNrAAAAAQww+888Iwwt/8A/wD/AO++++xxBSgMe9993/3nCPdu5FLM018/zz38889/"
    "/wD/AMwwww4w7z//AP8A/wA800000AAABDfHnzz777777a7CAAw4Az//AP8AOUsDyZST/AmqAh1qRzDGDDTfLjDjHAM86A0MEM8889//AP8A/w"
    "D/AP8A/wDzyYYf/wDKI5jHHCDzzwAz7nU9i4KIiHjMvv77w7ZsIRvP7a667674466/3kw//wDyNDDDDzzy++6//wB//wD/AP8A/wDLJIEAAAr/"
    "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"
    "7fdqV9FSv8DXSjtKO0o7Sjt9VHaVL+uutSpX1UdpR2lSpX11KlSpUqVKlSpUqV/Bo7SjtKO0o7SiY++EqVKlSpT+Jf01KlSpUr6WVKlSpUqV0q"
    "VKlSpUqVK6BcqVKlSpUqVKlSpUqVKlSpUCvrCvtJcqVKlSv4FSvqelSpUqVK6VKlSpUqVKlSpXWpUqVKgfaqVKlSvqC/sVK+5ydKlSpUqVK61K"
    "lSpUqVAgV/HqVKlSpUqVKlSpUqVKlSpUqVKlSpUqV9s+7UqVKlfcqVKlSpUqVKlSpX01KlSpUroNfRUqV1qVKlSpX1VK6XL+mpUqVK8yvMrzKl"
    "eZUCVK+mpUqVKlSpUqVKlSpUqVK/mV/JqV0qVKlSpUqV1qVKlSpUqVKlP0BcqV/HplSpX0VKlfQfXUqVK+ipUqV/LqVKlfRUqVKlSpUqVK/wAP"
    "X3j66gSpUqVK+k61KlSvqCulSpUqVK/yVfcqV9qpUqVKlSpUrpUqVKlSpX2n/AnWpUqV9J/FOlfWfwX+XcuXLly/8AfwqlSpX2z7BD/9C/zalH"
    "aVKlSpUqV/kwuO37NdEv8AyT0ZX2alSpUftXL+3UqVK+8ffeh9dHaUdpR2lHaUdpR2lHaUdpR2lHaXL+q5f0H26lf4epUr7Ny5cuP2alSpUr7l"
    "/YqVKlSpX11KlSpUqV9ipUrrUqVKlSpUqVKlSpUqVKlSpUqVAr+DUr7dSv5FfxTpX3a6nWpUr66lSpXWpUqVK61KlSpUqVKlSulSutSpUrrUqV"
    "Klf4irlSvd/hVKlSpUqP2KlSpUqVKgSpX3fbrUC5Ur6alSpUqBK8ypUqVKlSpUqVKldKlSpUqVKlSpXSon1VK+qpXWpUqVKlSpUqVKlSpUqVKl"
    "SpUqVKlSpUqVKlSpXXUuXL61KlSpU9UqV9xLlT1T1z1ypUqVK6V1qVK/gBcqVK+qpX1EqVKlSpUqVKlSvuVKldalSpUqVK61KgSulSvpqVKlSp"
    "UqVKlSpUqVKlSpUqVKlSpUror6alSpUqVKlSutSpX2alSpUr6KlSpTCKlSv4Z9g61KlSpUCvt8ykLYZJXSpUqVKldLlypUqVKlSpUqVKlSpUIy"
    "pUqVKlQP5tSpUqVKlSvs1LdpUqVKlSpX1pK+g/nKuV9g+1h1uWLjrBuMXev0EtauYKZvTGhbiWOmXH/OP11KlSpUqVKlSpUqVKlSpUqPQ/mj7B"
    "9k+sLnqLDoMMOgDcNxRb9otJz7SnhNVX4TuChl9kSverwelo+elSv82/wX7Dv+afaPsH2KFBmDBB5Geh9G38pgzkJU9EdW/jg6jWuN6y08PZ8y"
    "0dn+BqVKlSpUqVKlSpUqV91L/wAlX8VQ3KqH1lR2B9+GAGlEGkIKrcqVAkfKJkM3qDdOd0G0zno7i+1cAk98Y8e8SVfCWotxRKNrP+Zr+Pcvo/"
    "wSUdoB2lO0p2lO3015leYSvuiAHynDPPD0l0E6mtNO+RL8B656GGdhubCKFRfRxHOtpWy7OZSg4F/E3MJTGvEUXaXBOah4gYOljG75fiNOIQsj"
    "O8/Ar0lva7sMy6IX0qVKlSpUqUlHaUdpR2lO0o7SnaUSiUSjt9VdalSpUqVE+xUr/AEuXL6UdpR2lHb7p1OlSvoqVKldalfYq6M3BtWmGA6mb/"
    "8AMR0lYjlW2JLxA+CIhTIDmUDi1kxOdIAMB0uWVWchqavmDJyJ6X1QeJ3pIoeRK9qiC7iJLSVBfZimMH4Z+YzEGKFj7yrKHzKTbfWpUqV0qVKl"
    "SpUqVK61cqVKlSpX1sqVK+m5f2Ur/BBKlSpU9c9c9c9cqVKgSpUqVKlfTUr6alSo0FuovwPMxWLABQQbamRtX/WIQSN3BTw7MHax2gtpZyQiQi"
    "11LakGkY0CQyygTV6/2T/5KlSuq3KM4g7qe8dAFQeHX9QVIXyS1G2/8Y4rOAwwKdgmBaPowLPPaVKlSpU9UqeqVPVKlSp6pUqVKlSpU9Uqeqeq"
    "eqeqJX01KlSpUSVK+zRKlEqUT1T1T1T1T1T1SvtVKlSpUrzK8yvMqVKgfcJUqVKlSutSvoqVArpUr5jo9wlMICXMrmVRb/WBiio4CXBY4neXDY"
    "4CBV94btdzSEtXEYUDSaD2YlW+X7Jf76X9dI9kbrNJblT3lSi8ke5faImfhsjD25MWjX+r8QUyHjGOGuZfSpUqVKlSpUqVKlSpUqVKlSpUqVKi"
    "SpUqVKlSpXW5cqVKlSpUqVK+k+qpUqVKiV/BC5X2j6yVKlSpUr6bImHULYQAYmlw0wq2zZDXdWzIRKHXxBtS42+Y0xXBjDomZZi4Tao9BCEY2+"
    "5LKiWSpY66EY/TV7j2I8GBLgSkqVEhXFGAzZaxdfPgfmLr5wb/ADKb7sEfoL7M1ue38ipUqVKlRK6VKlSpUqVKlSpUrotLSutfTUqVKiSpUqVK"
    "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"
)

# 設定列圖示(60x60 去背 PNG)
UI_ICONS = {
    "file": (
        "iVBORw0KGgoAAAANSUhEUgAAADwAAAA8CAYAAAA6/NlyAAACvklEQVR4AeyYv2sUQRTHv28lhiiIomipiEbBmFsVbETij0IL0cbawv9A"
        "SHF3NlfI3QmKvWBlaxpNKSbBiIWFtwZFjPgHSNBGkDu9fc4Gzkuy3O3OZCf3NpllH7c7b+bd9/O+s8Wuhy12OODNbriZw6XCNZQLT1Dy"
        "ZzONcuElSoUi7p46aKvx+sDFk3tA9AKg2yBMZBqgyyCqIQynUDmyCxYOfWDQVQs6VpckOoPWzhlU/N2rE+u/0wcm78D6/zZNBTqNFjKH"
        "1gdOozW7Of4ydPQYZVQzG2DGHVQbZByMoA+PD/JeZ7W9swHuozaTFNEJNHk+C+h8AEdd60CXju+Nbk1DMvBiDCqCxvAcKqP7YrmUAzKA"
        "CRzT64VXwLwQG4+gWyNqe5tBywCOUamBP0M/wOEEmD+ruzUnHUMEPTm+f00i8VYGMINiSkfahPrCTwz/Pt8TeojeQhNaBnCMdsVA5ctS"
        "T2iiw9CElgvc5On/LybNHc/UHvi7og3dywh6uzeP8vhYd7DnFeQCE51TkN2XE1A/oKNgmuqN2c3IACZudyUZXhGNougfSlotA5jpVZLQ"
        "VHkPiW9XMoC34TEY77ABhwzge41F1Bpn0eYxhLiYKpjfmPRHBnBH+f3gI+qN2VRBtNRZpvMrC1hHueFcB2zYuNwscw7nxipDoc5hw8bl"
        "ZplzODdWGQp1Dhs2LifLIPgDgKUWui1tqbFiyjqHxVhhSYhz2FJjxZR1DouxwpIQ57Clxoop6xwWY4UlIc5hS40VU9Y5LMYKG0JUTeew"
        "aoL+SXiEss8bGsANfaHuE0+KnlH4K8WswUwJW4na9J/hFp6DmQdD1Odfmb+h/ulrnxnLKX3gBx++q5XXFfRTMOYGHuAZgB8qHTeVrsRT"
        "HzgqWQumUQtuoda4MPCoBpdQDSZRD95H0pLCDDipquD8lgP+BwAA//9BXwrmAAAABklEQVQDAJmtfIjHYzabAAAAAElFTkSuQmCC"),
    "out": (
        "iVBORw0KGgoAAAANSUhEUgAAADwAAAA8CAYAAAA6/NlyAAADlUlEQVR4AexYP2sUQRR/c0LgQkxlKWghCClym0oRbPUrCBYWgoURwRg1"
        "tzYB4S5igk30A1j4FfIJJGUuBsHSwkLEJo1yRTL+3tuc5G5m9ryZ2Uv2smHezsz7N7/fvLnN7tbojP1VhCe94FWFqwrH3oG0sUZp8i0T"
        "jGPnH5JvvEf65cIlIvWCiNCzYLySXMZ8bG28hPXhbYNZTd8ydAUqxkxYTRtctEVnOMVTjJdwPNzemSrC3ltXksCqwiUplDfMqsLeW1eS"
        "wLNWYaoIl+RkesOsKuy9dSUJrCpckkJ5w4xX4ebCHK3OzXgjcQWuXpklzu2yj6gPJ8wk08Y2Kf2FulM/8elmcUQMbvc0WaTuzA/JnSaf"
        "YmxoOOHu1GMidZ34T1Ed3Saljafow1qWY5OynJzrBjb0IQ9CJJww0TUTgFoHaf52ZZr+R5M2EIschq+2rGU45SoiED5Ys6+g8HXSo9JS"
        "WcTakir1yqYeRRdOuL23TaRX7IuiSlItu9XQii9iDAMrsEar0+FRiIQT5tVbu69BepmHpqBaUjXT0qcRH/j2KXsTvUyyRm/u38chzOu3"
        "djdIHz7joSmoWnN+GTcgbdgUafzecZODj2FkhZDd4FEMiUeY0bQ/r6PS9uOtam9A7QG79Ykm6JxkV1DZaGR53biEOaMcPVSFx4OiaG5Q"
        "haqbOnFCDsklk2iX+IQZGh9vAmAeewliJYdXcE4QFfgBQADjzpq7vM2IGIm12cJ1xVS4h4uPpNbN3nR4L2Rxxx/u6etRLGFG1d7FgwmO"
        "KI9zBT68Qbk+4cbiCTNGOaKoHo+tApv4WI1RlcMJP7lYxxtQEryqVA/EjETQic0wjKZIk4QY65CofMLNxhLVL/xGjh2Q3qfm/E2M/VtG"
        "7NG/BIe0iP+zYb9ZxpQm+8i5I1gZMyauVnMZMr26n/VynSVVuyOjkEur845aHSWy1nkfkkpiM0yzMpZLH2bRHL+4CT+/et58KNDZe+/x"
        "DCc+HsDEDzeM3YHLTXi6fs6I0crUGU5jVtgw2bAfwXITPnKYtK4iPGkVHeRTVXhwRyZtXlV40io6yGe0Citq4BET36CS0yOMaZCVaw79"
        "aIQRUPbmJrz/q1tacjnY3YTffv8DwluQsrUtyrBbcbsJs7s+WEL3EVKW9oEyzE68+YTbe1/xGncXkr3O9V7rTm9/jxizk26RXy1zFj1J"
        "U36FTxJZQWtXhAva2FOT9i8AAAD//5SAqbYAAAAGSURBVAMADzo8iFdtaZMAAAAASUVORK5CYII="),
    "mode": (
        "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"),
    "target": (
        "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"),
    "clean": (
        "iVBORw0KGgoAAAANSUhEUgAAADwAAAA8CAYAAAA6/NlyAAACVElEQVR4AeyZsUoDQRCG50J8BhXtBEELk9rWXrQVH8AHUNGLoKLkToOl"
        "itgqNj5CWksxiWAj2AgidjYiUW+dUQLhbu9y7mUju5mwQ5Lbnfvnmz9FJslBnz0Y2HbD2WF22LIO8EfaMkMjOOxwpCWWXWCHLTM0ghPv"
        "cKk4DeuFNXCLW0YF1Uy1R1B/L8iB3WIJBFyB43h4bNOooJqpdmLAwsNLDgxiNnzQvPdyhhhgaJoHGKlYyhAHfBJJN++CjAHkwOX6GXw6"
        "I8i4irFtVohl+GgOAzFg4eElB6ZT+zdPUK5VMLbMivoBVO6eCUEW8cCy0xZcY2ALTExEYIcT22PBJjtsgYmJCOxwYnvCm6tTo1AqLPVs"
        "fCQt0gzX8Yf36g6vTA5BPvcIwjlGvd6MkKRFmu7EMGoqLXXgfH5eSbEbSWJgTvU26sDwryOkdPRL0wR14GDgEoR4SSPS1TOkSdqKN1UH"
        "3rt+Ba8+CAEsonZvRsggWPjRJG0UVVnqwC01v3bes/HRb1y0ZNWeIeYHANW7GZCX3WEDINtLZOD2btj4mh220dV2Jna4vRs2vtbrsDs1"
        "g/9AbqQeH9cLeBZzNHZaH7BbPMXvNVX8B3IH699MFY6DZ3NVbBDmYoaGpQ9YQJbxUXn869QjfcCOeOskHrsvxHvsXsYNfcACjjLUdpgh"
        "NzFVH7BX93E0GQcBJaxgO10ELgRfYzgC+nhey9IHTOXu1u7Bq5XTj48ND/zbB0rVFXqBdVWd4b79BYyNYmBsgtWLHbbaXoRjh7EJVi92"
        "2Gp7Ea7vHP4GAAD//332tAsAAAAGSURBVAMAYAGriCIWmGoAAAAASUVORK5CYII="),
}


# ============================ 圖形介面 (CustomTkinter；Windows 11「設定」風格) ============================
def launch():
    import base64
    import datetime
    import io
    import queue
    import threading
    import time
    import tkinter as tk
    from tkinter import filedialog, font as tkfont, messagebox

    import customtkinter as ctk
    from PIL import Image, ImageDraw, ImageTk

    # ---- 配色 / 字型 ----
    BG, CARD, LINE = "#F3F3F3", "#FFFFFF", "#E2E2E2"
    INK, MUTED, TRACK = "#1B1B1B", "#5F5F5F", "#E6E6E6"
    ACCENT, ACCENT_HOVER, WARN = EVA_MID, "#00612A", "#B5261E"
    START, START_HOVER, WARN_HOVER = "#D95F02", "#B54E00", "#8F1D17"       # 開始鈕用橘色，與其他綠色控制項區隔

    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("EVAAir.SatisfactionDashboard.Builder")
        except Exception:
            pass
    ctk.set_appearance_mode("light")
    win = ctk.CTk(fg_color=BG)
    win.title(APP_TITLE)
    f_text = ctk.CTkFont(UIFONT, 14)
    f_bold = ctk.CTkFont(UIFONT, 14, "bold")
    f_small = ctk.CTkFont(UIFONT, 12)

    # 視窗高度依螢幕(含縮放比例)調整；內容放不下時中間區域可捲動
    scale = ctk.ScalingTracker.get_window_scaling(win)
    win_h = int(min(760, max(570, win.winfo_screenheight() / scale - 90)))
    win.geometry(f"860x{win_h}")
    win.minsize(760, 570)

    # 視窗/工作列圖示(長榮尾翼)；提供多種尺寸，避免縮小後模糊
    _icon_src = Image.open(io.BytesIO(base64.b64decode(EVA_ICON_B64))).convert("RGBA")
    app_icons = [ImageTk.PhotoImage(_icon_src.resize((n, n), Image.LANCZOS), master=win)
                 for n in (128, 64, 48, 32, 24, 20, 16)]

    def set_icon(w):
        # CustomTkinter 在 Windows 會於 0.2 秒後以 iconbitmap 套用自己的圖示，且優先於 iconphoto；
        # 標記為「已自訂圖示」即不會套用。
        w._iconbitmap_method_called = True
        w.iconphoto(w is win, *app_icons)
    set_icon(win)

    def image(b64, height):
        im = Image.open(io.BytesIO(base64.b64decode(b64)))
        return ctk.CTkImage(im, size=(round(im.width * height / im.height), height))

    # ---- 共用元件 ----
    def label(parent, text, font=None, color=INK, **kw):
        return ctk.CTkLabel(parent, text=text, font=font or f_text, text_color=color, anchor="w", justify="left", **kw)

    def button(parent, text, cmd, primary=False, width=0):
        colors = (dict(fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="#FFFFFF", border_width=0) if primary else
                  dict(fg_color="#FDFDFD", hover_color="#F0F0F0", text_color=INK, border_width=1, border_color="#D0D0D0"))
        return ctk.CTkButton(parent, text=text, command=cmd, height=34, width=width, corner_radius=4,
                             font=f_bold if primary else f_text, **colors)

    def entry(parent, var, **kw):
        return ctk.CTkEntry(parent, textvariable=var, font=f_text, height=32, corner_radius=4, border_width=1,
                            border_color="#CFCFCF", fg_color="#FFFFFF", text_color=INK, **kw)

    def checkbox(parent, text, var, **kw):
        return ctk.CTkCheckBox(parent, text=text, variable=var, font=f_text, text_color=INK, checkbox_width=20,
                               checkbox_height=20, corner_radius=4, border_width=1, fg_color=ACCENT,
                               hover_color=ACCENT_HOVER, **kw)

    def segmented(parent, values, cmd, width):
        return ctk.CTkSegmentedButton(parent, values=values, command=cmd, width=width, dynamic_resizing=False,
                                      bg_color=CARD, font=f_text, height=34, corner_radius=5,
                                      border_width=2, fg_color=TRACK, unselected_color=TRACK,
                                      unselected_hover_color="#DADADA", selected_color=ACCENT,
                                      selected_hover_color=ACCENT_HOVER, text_color="#FFFFFF")

    def fix_segment_colors(seg):
        """未選取的選項用深色字(元件本身只支援單一文字色)。"""
        for value, btn in seg._buttons_dict.items():
            btn.configure(text_color="#FFFFFF" if value == seg.get() else INK)

    def dialog(title):
        """在主視窗內開啟設定面板，回傳 (遮罩, 內容區, 按鈕列)。
        不使用獨立的強制回應視窗：主視窗最小化時，Windows 會因此無法從工作列還原。"""
        shade = tk.Canvas(win, bg=BG, highlightthickness=0, bd=0)       # 蓋住整個主畫面，開啟期間不能操作後方
        shade.place(x=0, y=0, relwidth=1, relheight=1)

        def _paint(_e=None):
            img = Image.blend(view["base"], Image.new("RGB", view["base"].size, "#3A4650"), 0.35)
            shade.img = ImageTk.PhotoImage(img, master=win)
            shade.delete("bg")
            shade.create_image(0, 0, anchor="nw", image=shade.img, tags="bg")
        shade.bind("<Configure>", lambda e: win.after(30, lambda: shade.winfo_exists() and _paint()))
        _paint()
        panel = ctk.CTkFrame(shade, fg_color=BG, bg_color="#A9B4BC", border_color="#C4CBD0", border_width=1,
                             corner_radius=8)
        panel.place(relx=0.5, rely=0.5, anchor="center")
        label(panel, title, ctk.CTkFont(UIFONT, 16, "bold"), height=24).pack(anchor="w", padx=22, pady=(12, 6))
        body = ctk.CTkFrame(panel, fg_color=CARD, border_color=LINE, border_width=1, corner_radius=8)
        body.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        inner = ctk.CTkFrame(body, fg_color="transparent")
        inner.pack(padx=20, pady=12)
        btns = ctk.CTkFrame(panel, fg_color="transparent")
        btns.pack(fill="x", padx=14, pady=(0, 12))
        return shade, inner, btns

    def show_dialog(shade, focus, cancel=None):
        """顯示面板並等待關閉；按 Esc 視同取消。"""
        esc = win.bind("<Escape>", lambda _e: (cancel or shade.destroy)(), add="+")
        focus.focus_set()
        win.wait_window(shade)
        try:
            win.unbind("<Escape>", esc)
        except tk.TclError:                          # 主視窗已關閉
            pass

    # ---- 狀態 ----
    state = {"files": [], "targets": None, "running": False, "done": None,
             "phase": "idle", "control": None}      # targets：自訂目標值，None=使用引擎預設；phase：執行鈕的狀態(見 RUN_LOOKS)
    log_q = queue.Queue()
    prog = {"cur": 0.0, "tgt": 0.0, "stage": "", "start": 0.0, "eta": None, "color": ACCENT,
            "hold": None}                             # hold：按下暫停的時間；None=未暫停
    MODES = {"重建所有頁籤": "FULL", "僅更新資料與標題": "DATA_ONLY"}
    CLEANS = {"自動偵測": "auto", "一律清理": "force", "不清理": "off"}
    out_var = tk.StringVar(win, os.path.join(app_dir(), "EVA_旅客滿意度互動分析.xlsx"))
    clean_keep_var = tk.StringVar(win, "14 16 17 18 26")
    clean_header_var = tk.StringVar(win, "3")
    clean_qcol_var = tk.StringVar(win, "題號")
    clean_sub_var = tk.BooleanVar(win, False)
    clean_pwd_var = tk.StringVar(win, "")          # 檔案開啟密碼(常為人事代號)
    # 清理後另存乾淨檔(預設網路資料夾，可修改)；檔名自動為「全球顧客滿意度 (MMMYYYY)_cleaned.xlsx」
    DEFAULT_CLEAN_DIR = (r"\\omdfile\omd\PMS\17.WS服務檢討會-顧客滿意度與OCSS"
                         r"\01 全球滿意度彙整\01 顧客滿意度統計\滿意度資料庫\RAW DATA")
    clean_save_var = tk.BooleanVar(win, True)
    clean_savedir_var = tk.StringVar(win, DEFAULT_CLEAN_DIR)

    # ================ 主畫面：以畫布繪製，讓背景照片能透過半透明卡片顯示 ================
    # Tk 元件不支援透明，故標題、卡片底、說明文字與圖示都直接畫在畫布上，只有按鈕等控制項是真正的元件。
    #   page：整個視窗(標題、執行區、頁尾)；mid：中間可捲動的設定卡片
    # 版面座標一律用「邏輯像素」，由 px() 依螢幕縮放比例換算。
    page = tk.Canvas(win, bg=BG, highlightthickness=0, bd=0)
    page.place(x=0, y=0, relwidth=1, relheight=1)
    mid = tk.Canvas(page, bg=BG, highlightthickness=0, bd=0)
    MARGIN, HEAD_H, FOOT_H, LOG_H = 28, 74, 30, 150

    photo = Image.open(io.BytesIO(base64.b64decode(BACKGROUND_B64))).convert("RGB")
    logo_src = Image.open(io.BytesIO(base64.b64decode(EVA_LOGO_HDR_B64))).convert("RGBA")
    icon_src = {k: Image.open(io.BytesIO(base64.b64decode(v))).convert("RGBA") for k, v in UI_ICONS.items()}
    view = {"size": None, "scale": 1.0, "yoff": 0, "log": False, "pending": None}
    items, used, cache = {}, set(), {}
    desc = dict.fromkeys(("files", "out", "mode", "target", "clean"), "")
    run_text = {"text": "就緒", "color": INK, "note": ""}

    def px(v):
        return round(v * view["scale"])

    def canvas_font(size, bold=False):
        key = (size, bold, view["scale"])
        if key not in cache:
            cache[key] = tkfont.Font(win, family=UIFONT, size=-px(size), weight="bold" if bold else "normal")
        return cache[key]

    def scaled(name, src, height):
        key = (name, height, view["scale"])
        if key not in cache:
            h = px(height)
            cache[key] = ImageTk.PhotoImage(src.resize((max(1, round(src.width * h / src.height)), h), Image.LANCZOS),
                                            master=win)
        return cache[key]

    def fit(text, fnt, width, middle=False):
        """文字超出可用寬度時以「…」省略；middle=True 省略中間(路徑用，保留檔名)。"""
        if fnt.measure(text) <= width:
            return text
        for n in range(len(text) - 1, 1, -1):
            head = n // 3 if middle else n
            short = text[:head] + "…" + (text[-(n - head):] if middle else "")
            if fnt.measure(short) <= width:
                return short
        return "…"

    def put(cv, key, kind, x, y, **opts):
        """建立或更新畫布項目(同 key 重複使用，避免閃爍)；本輪未使用的項目由 redraw 清除。"""
        used.add((cv, key))
        if (cv, key) in items:
            cv.coords(items[cv, key], x, y)
            cv.itemconfigure(items[cv, key], **opts)
        else:
            items[cv, key] = getattr(cv, f"create_{kind}")(x, y, **opts)

    def put_text(cv, key, x, y, text, size, color=INK, bold=False, anchor="w", width=None, middle=False):
        fnt = canvas_font(size, bold)
        put(cv, key, "text", px(x), px(y), anchor=anchor, font=fnt, fill=color,
            text=fit(text, fnt, px(width), middle) if width else text)

    def put_link(cv, key, x, y, text, command, color=MUTED, size=12, anchor="w"):
        """可點選的文字；直接畫在畫布上，不會有底色塊。"""
        new = (cv, key) not in items
        put_text(cv, key, x, y, text, size, color, anchor=anchor)
        item = items[cv, key]
        cv.tag_bind(item, "<Button-1>", lambda _e: command())
        if new:
            cv.tag_bind(item, "<Enter>", lambda _e: cv.configure(cursor="hand2"))
            cv.tag_bind(item, "<Leave>", lambda _e: cv.configure(cursor=""))

    def put_widget(cv, key, x, y, widget, anchor="e"):
        put(cv, key, "window", px(x), px(y), anchor=anchor, window=widget)

    def make_background(w, h):
        """照片等比放大填滿視窗(以建築上的 EVA AIR 字樣為中心裁切)後淡化；另備一份疊上白色的卡片底。"""
        r = max(w / photo.width, h / photo.height)
        bw, bh = max(w, round(photo.width * r)), max(h, round(photo.height * r))
        left = min(max(0, round(bw * 0.64 - w / 2)), bw - w)
        top = (bh - h) // 2
        full = photo.resize((bw, bh), Image.LANCZOS).crop((left, top, left + w, top + h))
        view["base"] = Image.blend(Image.new("RGB", (w, h), BG), full, WATERMARK_OPACITY)
        view["glass"] = Image.blend(view["base"], Image.new("RGB", (w, h), CARD), CARD_OPACITY)
        # 控制項圓角外側的底色取卡片平均色，與背景融合
        avg = "#%02x%02x%02x" % view["glass"].resize((1, 1), Image.BOX).getpixel((0, 0))
        for w_ in card_widgets:
            w_.configure(bg_color=avg)
        scrollbar.configure(bg_color="#%02x%02x%02x" % view["base"].crop((w - px(15), 0, w, h))
                            .resize((1, 1), Image.BOX).getpixel((0, 0)))

    def rounded_mask(w, h, radius):
        key = ("mask", w, h, radius)
        if key not in cache:
            mask, corner = Image.new("L", (w, h), 255), Image.new("L", (radius * 4, radius * 4), 0)
            ImageDraw.Draw(corner).ellipse((0, 0, radius * 8, radius * 8), fill=255)
            corner = corner.resize((radius, radius), Image.LANCZOS)
            for flip_x in (0, 1):
                for flip_y in (0, 1):
                    c = corner.transpose(Image.FLIP_LEFT_RIGHT) if flip_x else corner
                    c = c.transpose(Image.FLIP_TOP_BOTTOM) if flip_y else c
                    mask.paste(c, (flip_x * (w - radius), flip_y * (h - radius)))
            cache[key] = mask
        return cache[key]

    def paint(cv, name, box, cards):
        """將背景與卡片(邏輯座標 x,y,w,h，相對於畫布)合成一張圖，作為畫布底圖。"""
        img = view["base"].crop(box)
        glass = view["glass"].crop(box)
        for x, y, w, h in cards:
            x0, y0, w0, h0 = px(x), px(y), px(w), px(h)
            if y0 >= img.height or y0 + h0 <= 0:
                continue
            m = rounded_mask(w0, h0, max(2, px(8)))
            img.paste(Image.new("RGB", (w0, h0), "#D3D9DE"), (x0, y0), m)          # 外框
            inner = rounded_mask(w0 - 2, h0 - 2, max(2, px(8) - 1))
            region = glass.crop((x0 + 1, y0 + 1, x0 + w0 - 1, y0 + h0 - 1))
            img.paste(region, (x0 + 1, y0 + 1), inner)
        view[name] = ImageTk.PhotoImage(img, master=win)
        put(cv, "bg", "image", 0, 0, anchor="nw", image=view[name])
        cv.tag_lower(items[cv, "bg"])

    # ---- 控制項 ----
    add_btn = button(mid, "＋ 新增檔案", lambda: do_add(), width=112)
    clear_btn = button(mid, "清空", lambda: do_clear(), width=64)
    choose_btn = button(mid, "變更…", lambda: choose_out(), width=72)
    mode_seg = segmented(mid, list(MODES), lambda _v: sync_mode(), 310)
    mode_seg.set("重建所有頁籤")
    target_btn = button(mid, "設定…", lambda: open_target_settings(), width=72)
    clean_seg = segmented(mid, list(CLEANS), lambda _v: sync_clean(), 282)
    clean_seg.set("自動偵測")
    clean_btn = button(mid, "設定…", lambda: open_clean_settings(), width=72)
    RUN_W = 144
    f_run = ctk.CTkFont(UIFONT, 16, "bold")

    def run_button(text, cmd, color, hover, width=RUN_W):
        b = button(page, text, cmd, primary=True, width=width)
        b.configure(height=44, font=f_run, corner_radius=6, fg_color=color, hover_color=hover)
        return b
    # 同一位置依狀態切換：開始產生 / 暫停＋停止 / ✓ 完成 / 重新產生
    run_btn = run_button("開始產生", lambda: RUN_LOOKS[state["phase"]][3](), START, START_HOVER)
    pause_btn = run_button("暫停", lambda: on_pause(), "#5C6670", "#454D55", 68)
    stop_btn = run_button("停止", lambda: on_stop(), WARN, WARN_HOVER, 68)
    RUN_LOOKS = {"idle": ("開始產生", START, START_HOVER, lambda: on_run()),
                 "done": ("✓ 完成", ACCENT, ACCENT_HOVER, lambda: reset_progress()),
                 "failed": ("重新產生", WARN, WARN_HOVER, lambda: on_run())}
    log = ctk.CTkTextbox(page, height=LOG_H, font=f_small, fg_color="#FAFAFA", text_color=INK, border_width=1,
                         border_color=LINE, corner_radius=4, wrap="word", state="disabled")
    scrollbar = ctk.CTkScrollbar(page, width=12, fg_color="transparent", button_color="#B9C0C5",
                                 button_hover_color="#98A1A7", command=lambda *a: on_scrollbar(*a))
    card_widgets = [add_btn, clear_btn, choose_btn, mode_seg, target_btn, clean_seg, clean_btn, run_btn, pause_btn, stop_btn,
                    log]

    def redraw():
        """依視窗大小、捲動位置與目前狀態重畫主畫面。"""
        view["pending"] = None
        w, h = win.winfo_width(), win.winfo_height()
        if w < 50 or h < 50:
            return
        scale = ctk.ScalingTracker.get_window_scaling(win)
        if view["size"] != (w, h) or view["scale"] != scale:
            if view["scale"] != scale:
                cache.clear()
            for key in [k for k in cache if k[0] == "mask"]:
                del cache[key]
            view.update(size=(w, h), scale=scale)
            make_background(w, h)
        used.clear()
        W, H = w / scale, h / scale
        card_w = W - MARGIN * 2
        run_h = 84 + (LOG_H + 12 if view["log"] else 0)
        run_y = H - FOOT_H - 6 - run_h
        mid_h = run_y - HEAD_H - 6                  # 設定區可視高度

        # ---- 整頁：標題、執行區、頁尾 ----
        paint(page, "page_img", (0, 0, w, h), [(MARGIN, run_y, card_w, run_h)])
        put_text(page, "title", MARGIN, 32, APP_TITLE, 22, bold=True)
        put_text(page, "subtitle", MARGIN, 56, APP_SUBTITLE, 12, MUTED)
        put(page, "logo", "image", px(W - MARGIN), px(40), anchor="e", image=scaled("logo", logo_src, 36))
        view["bar"] = (MARGIN + 16, MARGIN + card_w - 16 - RUN_W - 16, run_y + 40)    # 進度條左右端與高度
        draw_progress()
        put_link(page, "log_link", MARGIN + 16, run_y + 62, "收合處理記錄 ▴" if view["log"] else "檢視處理記錄 ▾",
                 lambda: show_log(not view["log"]))
        if state["running"]:
            put_widget(page, "stop_btn", MARGIN + card_w - 16, run_y + 42, stop_btn)
            put_widget(page, "pause_btn", MARGIN + card_w - 16 - 76, run_y + 42, pause_btn)
        else:
            put_widget(page, "run_btn", MARGIN + card_w - 16, run_y + 42, run_btn)
        if state["done"]:
            put_link(page, "open", MARGIN + 116, run_y + 62, "開啟所在資料夾", open_result, ACCENT)
        if view["log"]:
            log.configure(width=card_w - 32)
            put_widget(page, "log", MARGIN + 16, run_y + 82, log, "nw")
        put_link(page, "about", MARGIN, H - FOOT_H / 2 - 2, "關於本程式", open_about, ACCENT)
        put_text(page, "foot", W - MARGIN, H - FOOT_H / 2 - 2, f"版本 {APP_VER}　{APP_DEPT}　最後更新 {APP_DATE}",
                 12, MUTED, anchor="e")

        # ---- 設定區 ----
        files = state["files"]
        files_h = 58 + (len(files) * 41 + 8 if files else 0)
        content_h = files_h + 4 * 68
        view["max"] = max(0, content_h - mid_h)
        view["yoff"] = min(max(0, view["yoff"]), view["max"])
        y = -view["yoff"]
        rows = (("out", "匯出檔", ((choose_btn, 72),)), ("mode", "產生模式", ((mode_seg, 310),)),
                ("target", "目標值", ((target_btn, 72),)), ("clean", "資料清理", ((clean_btn, 72), (clean_seg, 282))))
        tops = [y + files_h + 8 + i * 68 for i in range(len(rows))]
        x0, right = MARGIN, MARGIN + card_w - 16
        mid.place(x=0, y=px(HEAD_H), width=w - px(16), height=max(1, px(mid_h)))
        paint(mid, "mid_img", (0, px(HEAD_H), w - px(16), px(HEAD_H) + max(1, px(mid_h))),
              [(x0, y, card_w, files_h)] + [(x0, t_, card_w, 60) for t_ in tops])
        put_text(mid, "files", x0 + 16, y + 20, "資料檔", 14, bold=True)
        put_text(mid, "files_d", x0 + 16, y + 41, desc["files"], 12, MUTED)
        put_widget(mid, "add", right, y + 29, add_btn)
        put_widget(mid, "clear", right - 120, y + 29, clear_btn)
        for i, f in enumerate(files):
            fy = y + 58 + i * 41
            put(mid, f"line{i}", "image", px(x0 + 16), px(fy), anchor="nw", image=line_image(card_w - 32))
            put(mid, f"icon{i}", "image", px(x0 + 20), px(fy + 21), anchor="w", image=scaled("file", icon_src["file"], 20))
            put_text(mid, f"name{i}", x0 + 50, fy + 21, f["name"], 14, width=card_w - 210, middle=True)
            put_text(mid, f"size{i}", right - 38, fy + 21, _fmt_size(f["size"]), 12, MUTED, anchor="e")
            put_link(mid, f"rm{i}", right - 6, fy + 21, "✕", lambda path=f["path"]: do_remove(path),
                     "#B8BEC2" if state["running"] else MUTED, 13, "e")
        for t_, (key, title, controls) in zip(tops, rows):
            put(mid, key + "_i", "image", px(x0 + 16), px(t_ + 30), anchor="w", image=scaled(key, icon_src[key], 20))
            put_text(mid, key + "_t", x0 + 50, t_ + 20, title, 14, bold=True)
            cx = right
            for widget, width in controls:
                put_widget(mid, str(widget), cx, t_ + 30, widget)
                cx -= width + 8
            put_text(mid, key + "_d", x0 + 50, t_ + 41, desc[key], 12, MUTED, width=cx - x0 - 58, middle=key == "out")
        for key in [k for k in items if k not in used]:
            key[0].delete(items.pop(key))

        # ---- 捲軸(需要時才顯示) ----
        if view["max"] > 0:
            view["span"] = content_h
            scrollbar.set(view["yoff"] / content_h, (view["yoff"] + mid_h) / content_h)
            scrollbar.configure(height=mid_h)
            scrollbar.place(x=W - 15, y=HEAD_H)
        else:
            scrollbar.place_forget()

    def line_image(width):
        key = ("line", px(width))
        if key not in cache:
            cache[key] = ImageTk.PhotoImage(Image.new("RGB", (px(width), 1), "#D3D9DE"), master=win)
        return cache[key]

    def refresh(*_a):
        """合併短時間內的多次重畫要求。"""
        if view["pending"] is None:
            view["pending"] = win.after(10, redraw)

    def scroll_to(offset):
        view["yoff"] = min(max(0, offset), view.get("max", 0))
        refresh()

    def on_scrollbar(action, value, *_a):
        if action == "moveto":
            scroll_to(float(value) * view["span"])
        else:
            scroll_to(view["yoff"] + int(value) * 40)

    def on_wheel(e):
        w = str(e.widget)
        if w.startswith(str(page)) and not w.startswith(str(log)) and view.get("max"):   # 不影響記錄區與對話框
            scroll_to(view["yoff"] - e.delta / 120 * 60)

    def set_status(text, color=INK, note=""):
        run_text.update(text=text, color=color, note=note)
        draw_progress()

    def draw_progress():
        """繪製執行區的狀態文字、進度條與時間；執行中另有轉圈與流光動畫，表示程式仍在運作。"""
        if "bar" not in view:
            return
        x0, x1, y = view["bar"]
        now, running = time.monotonic(), state["running"] and prog["hold"] is None      # 暫停時動畫也停住

        def _line(key, a, b, color):
            used.add((page, key))
            coords = (px(a) + px(3), px(y), max(px(a) + px(3), px(b) - px(3)), px(y))
            if (page, key) not in items:
                items[page, key] = page.create_line(*coords, capstyle="round")
            page.coords(items[page, key], *coords)
            page.itemconfigure(items[page, key], fill=color, width=px(6), state="normal" if b > a else "hidden")

        filled = x0 + (x1 - x0) * prog["cur"]
        _line("bar_bg", x0, x1, "#DDE1E4")
        _line("bar_fg", x0, filled if prog["cur"] > 0 else x0, prog["color"])
        glow = x0 + (now * 0.45 % 1) * (x1 - x0 + 90) - 90     # 流光由左向右掃過已完成的部分
        _line("bar_glow", max(x0, glow), min(filled, glow + 90) if running else x0, "#4FB878")

        used.add((page, "ring"))                                # 轉圈(Windows 11 樣式)
        box = (px(x0 + 1), px(y - 28), px(x0 + 17), px(y - 12))
        if (page, "ring") not in items:
            items[page, "ring"] = page.create_arc(*box, style="arc", outline=ACCENT)
        page.coords(items[page, "ring"], *box)
        page.itemconfigure(items[page, "ring"], start=-now * 300 % 360, extent=100 + 60 * abs((now * 0.8) % 2 - 1),
                           width=px(2.5), state="normal" if running else "hidden")
        put_text(page, "status", x0 + (26 if running else 0), y - 20, run_text["text"], 14, run_text["color"], bold=True)
        put_text(page, "note", x1, y + 22, run_text["note"], 12, MUTED, anchor="e")

    win.bind("<Configure>", lambda e: refresh() if e.widget is win else None, add="+")   # 保留套件自己的處理
    win.bind_all("<MouseWheel>", on_wheel, add="+")

    def show_log(show):
        view["log"] = show
        refresh()
        if show:
            log.see("end")

    # ---------------- 說明文字同步 ----------------
    def sync_out(*_a):
        desc["out"] = out_var.get()
        refresh()

    def sync_mode():
        fix_segment_colors(mode_seg)
        desc["mode"] = ("內容最完整，請選入所有月份的檔案；會覆蓋分析頁的手動修改"
                            if MODES[mode_seg.get()] == "FULL" else
                            "只加入新的問卷，並更新標題與選單；保留分析頁的手動修改")
        refresh()

    def sync_target():
        desc["target"] = f"已自訂 {next(iter(state['targets']))} 年目標值" if state["targets"] else "使用預設目標值"
        refresh()

    def sync_clean():
        fix_segment_colors(clean_seg)
        mode = CLEANS[clean_seg.get()]
        text = {"auto": "有浮水印或標題不在第 1 列時才清理",
                "force": f"保留題號 {clean_keep_var.get().strip()}，標題第 {clean_header_var.get().strip()} 列",
                "off": "直接讀取，不清理"}[mode]
        if mode != "off" and clean_save_var.get():
            text += "；清理後另存一份"
        if clean_pwd_var.get().strip():
            text += "；已設檔案密碼"
        desc["clean"] = text
        refresh()

    # ---------------- 關於本程式 ----------------
    def open_about():
        dlg, body, btns = dialog("關於本程式")
        ctk.CTkLabel(body, text="", image=image(EVA_LOGO_HDR_B64, 36)).pack(anchor="w", pady=(0, 12))
        label(body, APP_TITLE, f_bold).pack(anchor="w")
        label(body, APP_SUBTITLE, f_small, MUTED, height=18).pack(anchor="w")
        label(body, f"版本 {APP_VER}　最後更新 {APP_DATE}\n長榮航空 {APP_DEPT}", f_small, MUTED)\
            .pack(anchor="w", pady=(4, 0))
        tk.Frame(body, height=1, bg=LINE).pack(fill="x", pady=14)
        label(body, "僅獻給在PMS奮鬥的每一位\n希望這個小工具能夠節省到大家的時間").pack(anchor="w")
        label(body, "此程式已開源，後續系統維護及更新請洽E09330").pack(anchor="w", pady=(10, 0))
        close = button(btns, "關閉", dlg.destroy, primary=True, width=80)
        close.pack(side="right")
        show_dialog(dlg, close)

    # ---------------- 目標值設定 ----------------
    def open_target_settings():
        win.configure(cursor="watch"); win.update_idletasks()
        try:
            import build_dashboard as engine         # 項目與預設值一律以引擎為準
        finally:
            win.configure(cursor="")
        items = [nm for nm, _ in engine.YEAR_ITEMS]
        dlg, body, btns = dialog("目標值設定")
        label(body, "設定各項目的滿意度目標值", f_bold).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))
        label(body, "適用年度").grid(row=1, column=0, sticky="w", pady=(0, 8), padx=(0, 28))
        year_var = tk.StringVar(dlg)
        year_ent = entry(body, year_var, width=90, justify="center")
        year_ent.grid(row=1, column=1, sticky="e", pady=(0, 8))
        cells = []                                   # 依項目順序：(StringVar, Entry)
        for i, nm in enumerate(items, 2):
            label(body, nm).grid(row=i, column=0, sticky="w", pady=2, padx=(0, 28))
            var = tk.StringVar(dlg)
            ent = entry(body, var, width=90, justify="center")
            ent.grid(row=i, column=1, sticky="e", pady=2)
            cells.append((var, ent))

        shown = []                                   # 最近一次由程式帶入的內容；用來判斷使用者是否改過

        def _fill(values):
            shown[:] = ["" if v is None else f"{v:.2f}" if round(v, 2) == v else str(v) for v in values]
            for (var, _e), text in zip(cells, shown):
                var.set(text)

        def _on_year(*_a):
            """改年度時帶入該年度的預設值；已手動修改過目標值則保留不動。"""
            if [var.get() for var, _e in cells] != shown:
                return
            try:
                _fill(engine.targets_for(engine.parse_year(year_var.get())))
            except ValueError:
                pass                                 # 年份尚未輸入完整

        def _reset():
            year_var.set(str(datetime.date.today().year))
            _fill(engine.targets_for(year_var.get()))

        if state["targets"]:
            (_y, _vals), = state["targets"].items()
            year_var.set(_y)
            _fill(_vals)
            shown.clear()                            # 自訂值視為手動修改，改年度時不覆蓋
        else:
            _reset()
        year_var.trace_add("write", _on_year)
        label(body, "只調整所選年度，過去年度的目標值不變。\n留空表示不設目標。", f_small, MUTED)\
            .grid(row=2 + len(items), column=0, columnspan=2, sticky="w", pady=(10, 0))

        def _bad(ent, msg):
            messagebox.showwarning("設定錯誤", msg, parent=win)
            ent.focus_set(); ent.select_range(0, "end")

        def _ok():
            try:
                year = engine.parse_year(year_var.get())
            except ValueError:
                return _bad(year_ent, "「適用年度」須為 2000～2099 的 4 位數字。")
            values = []
            for nm, (var, ent) in zip(items, cells):
                try:
                    values.append(engine.parse_target(var.get()))
                except ValueError:
                    return _bad(ent, f"「{nm}」的目標值須為 1～5 的數字，或留空。")
            state["targets"] = None if values == engine.targets_for(year) else {year: values}
            sync_target()
            dlg.destroy()

        button(btns, "還原預設", _reset, width=92).pack(side="left")
        button(btns, "取消", dlg.destroy, width=80).pack(side="right")
        button(btns, "確定", _ok, primary=True, width=80).pack(side="right", padx=(0, 8))
        show_dialog(dlg, cells[0][1])

    # ---------------- 資料清理設定 ----------------
    def open_clean_settings():
        variables = (clean_keep_var, clean_header_var, clean_qcol_var, clean_sub_var, clean_pwd_var,
                     clean_save_var, clean_savedir_var)
        snap = [v.get() for v in variables]
        dlg, body, btns = dialog("資料清理設定")

        def _row(r, text, hint=None):
            label(body, text).grid(row=r, column=0, sticky="w", padx=(0, 20), pady=(6, 0))
            if hint:
                label(body, hint, f_small, MUTED, height=18).grid(row=r + 1, column=1, sticky="w")

        _row(0, "保留題號", "多個題號以空白或逗號分隔")
        e_keep = entry(body, clean_keep_var, width=380)
        e_keep.grid(row=0, column=1, sticky="w", pady=(6, 0))
        checkbox(body, "一併保留子題（例：16.1 視為 16）", clean_sub_var).grid(row=2, column=1, sticky="w", pady=(4, 6))
        _row(3, "標題所在列", "僅「一律清理」使用；「自動偵測」會自動尋找標題列")
        e_header = entry(body, clean_header_var, width=80, justify="center")
        e_header.grid(row=3, column=1, sticky="w", pady=(6, 0))
        _row(5, "題號欄位名稱", "找不到此欄的工作表會保留全部資料列")
        entry(body, clean_qcol_var, width=180).grid(row=5, column=1, sticky="w", pady=(6, 0))
        _row(7, "檔案密碼", "通常為人事代號；檔案沒有密碼時留空")
        pw = ctk.CTkFrame(body, fg_color="transparent")
        pw.grid(row=7, column=1, sticky="w", pady=(6, 0))
        e_pwd = entry(pw, clean_pwd_var, width=180, show="●")
        e_pwd.pack(side="left")
        pwd_show = tk.BooleanVar(dlg, False)
        checkbox(pw, "顯示", pwd_show, width=70,
                 command=lambda: e_pwd.configure(show="" if pwd_show.get() else "●")).pack(side="left", padx=(10, 0))
        checkbox(body, "清理後另存一份乾淨檔", clean_save_var).grid(row=9, column=1, sticky="w", pady=(14, 0))
        _row(10, "另存資料夾", "檔名為「全球顧客滿意度 (MMMYYYY)_cleaned.xlsx」，同名檔會被覆蓋")
        sv = ctk.CTkFrame(body, fg_color="transparent")
        sv.grid(row=10, column=1, sticky="w", pady=(6, 0))
        entry(sv, clean_savedir_var, width=300).pack(side="left")

        def _browse():
            d = filedialog.askdirectory(parent=win, title="選擇清理檔另存資料夾",
                                        initialdir=clean_savedir_var.get() or app_dir())
            if d:
                clean_savedir_var.set(os.path.normpath(d))
        button(sv, "瀏覽…", _browse, width=72).pack(side="left", padx=(8, 0))

        def _reset():
            for var, value in zip(variables, ("14 16 17 18 26", "3", "題號", False, "", True, DEFAULT_CLEAN_DIR)):
                var.set(value)

        def _cancel():
            for var, value in zip(variables, snap):
                var.set(value)
            dlg.destroy()

        def _bad(ent, msg):
            messagebox.showwarning("設定錯誤", msg, parent=win)
            ent.focus_set(); ent.select_range(0, "end")

        def _ok():
            if not clean_keep_var.get().strip():
                return _bad(e_keep, "請至少輸入一個要保留的題號。")
            header = clean_header_var.get().strip()
            if not (header.isdecimal() and int(header) >= 1):
                return _bad(e_header, "「標題所在列」必須是大於 0 的整數。")
            if not clean_qcol_var.get().strip():
                clean_qcol_var.set("題號")
            sync_clean()
            dlg.destroy()

        button(btns, "還原預設", _reset, width=92).pack(side="left")
        button(btns, "取消", _cancel, width=80).pack(side="right")
        button(btns, "確定", _ok, primary=True, width=80).pack(side="right", padx=(0, 8))
        show_dialog(dlg, e_keep, _cancel)

    # ---------------- 清單與檔案操作 ----------------
    def refresh_list():
        good = []
        for f in state["files"]:
            try:
                good.append(file_info(f["path"]))
            except OSError:
                continue
        state["files"] = good
        desc["files"] = (f"已選 {len(good)} 個檔案，合計 {_fmt_size(sum(f['size'] for f in good))}" if good
                         else "請新增要匯入的 DataExport*.xlsx，可一次選取多個")
        refresh()

    def files_changed():
        refresh_list()
        if state["phase"] == "done":                 # 換了檔案，上一次的結果不再適用
            reset_progress()

    def do_add():
        paths = filedialog.askopenfilenames(
            title="選擇要匯入的原始資料檔(可多選)",
            filetypes=[("Excel 活頁簿", "*.xlsx *.xls"), ("所有檔案", "*.*")])
        for p in paths or ():
            ap = os.path.abspath(p)
            if ap not in [f["path"] for f in state["files"]]:
                state["files"].append({"path": ap})
        if paths:
            files_changed()

    def do_remove(path):
        if state["running"]:
            return
        state["files"] = [f for f in state["files"] if f["path"] != path]
        files_changed()

    def do_clear():
        if state["files"] and messagebox.askyesno("清空", "確定清空已選取的檔案清單嗎？(不影響原始檔)"):
            state["files"] = []
            files_changed()

    def choose_out():
        f = filedialog.asksaveasfilename(
            title="選擇匯出路徑與檔名", defaultextension=".xlsx",
            initialfile=os.path.basename(out_var.get()),
            initialdir=os.path.dirname(out_var.get()) or app_dir(),
            filetypes=[("Excel 活頁簿", "*.xlsx")],
            confirmoverwrite=MODES[mode_seg.get()] == "FULL")     # 僅更新資料時本來就要選既有檔案
        if f:
            out_var.set(os.path.normpath(f))

    # ---------------- 進度 / 記錄 ----------------
    def duration(sec):
        """秒數轉為易讀文字；較長的時間以 5 秒為單位，避免數字一直跳動。"""
        sec = int(sec)
        if sec >= 60:
            sec = round(sec / 5) * 5
        m, r = divmod(sec, 60)
        return f"{m} 分 {r} 秒" if m and r else f"{m} 分鐘" if m else f"{r} 秒"

    def tick():
        if state["running"]:
            prog["cur"] += (prog["tgt"] - prog["cur"]) * 0.15
            elapsed = (prog["hold"] or time.monotonic()) - prog["start"]
            note = f"已用 {duration(elapsed)}"
            if state["control"].stop_at is not None:
                note += "，正在寫入檔案，完成後結束" if state["control"].writing else ""
            elif prog["hold"] is not None:
                pass
            elif elapsed > 5 and prog["tgt"] > 0.05:
                eta = elapsed * (1 - prog["tgt"]) / prog["tgt"]
                prog["eta"] = eta if prog["eta"] is None else prog["eta"] + (eta - prog["eta"]) * 0.03
                note += "，即將完成" if prog["eta"] < 4 else f"，約剩 {duration(max(5, round(prog['eta'] / 5) * 5))}"
            else:
                note += "，正在估算剩餘時間"
            percent = int(prog["cur"] * 100)
            set_status("正在停止…" if state["control"].stop_at is not None else
                       f"{'已暫停' if state['control'].paused else '即將暫停'}（{percent}%）" if prog["hold"] is not None else
                       f"{prog['stage']}… {percent}%", note=note)
        win.after(50, tick)

    def on_progress(ratio, stage):                  # 由背景執行緒呼叫，只放入佇列
        log_q.put((ratio, stage))

    def log_write(s):                               # 由背景執行緒呼叫，只放入佇列
        log_q.put(s)

    def poll_log():
        try:
            while True:
                s = log_q.get_nowait()
                if isinstance(s, tuple):
                    prog["tgt"], prog["stage"] = max(prog["tgt"], s[0]), s[1]
                    continue
                log.configure(state="normal")
                log.insert("end", s)
                log.see("end")
                log.configure(state="disabled")
        except queue.Empty:
            pass
        win.after(80, poll_log)

    # ---------------- 執行 ----------------
    def set_running(running):
        state["running"] = running
        for w in (add_btn, clear_btn, choose_btn, mode_seg, target_btn, clean_seg, clean_btn):
            w.configure(state="disabled" if running else "normal")
        if running:
            show_paused(False)
            for w in (pause_btn, stop_btn):
                w.configure(state="normal")
        refresh_list()                              # 同步各檔案 ✕ 的顏色

    def set_phase(phase):
        """執行鈕的樣式：idle=開始產生、done=✓ 完成、failed=重新產生。"""
        state["phase"] = phase
        text, color, hover, _cmd = RUN_LOOKS[phase]
        run_btn.configure(text=text, fg_color=color, hover_color=hover)

    def reset_progress():
        """看過結果後，進度歸零、回到可開始的狀態。"""
        prog.update(cur=0.0, tgt=0.0, color=ACCENT)
        state["done"] = None
        set_phase("idle")
        set_status("就緒")
        refresh()

    def show_paused(paused):
        pause_btn.configure(text="繼續" if paused else "暫停", fg_color=ACCENT if paused else "#5C6670",
                            hover_color=ACCENT_HOVER if paused else "#454D55")

    def on_pause():
        if prog["hold"] is None:
            prog["hold"] = time.monotonic()
            state["control"].pause()
        else:                                       # 暫停的時間不計入已用時間與剩餘時間
            prog["start"] += time.monotonic() - prog["hold"]
            prog["hold"] = None
            state["control"].resume()
        show_paused(prog["hold"] is not None)

    def on_stop():
        for w in (pause_btn, stop_btn):
            w.configure(state="disabled")
        state["control"].stop()

    def worker(*args):
        err = None
        try:
            files, out_file, mode, clean, clean_opts, targets, control = args
            run_build(files, out_file, mode, clean, clean_opts, log_write, targets, on_progress, control)
        except RunStopped as e:
            err = e
            log_write("\n已停止產生，匯出檔沒有變更。\n")
        except Exception as e:  # noqa
            err = str(e) or e.__class__.__name__
            log_write(f"\n[錯誤] {err}\n")
        result.put((args[1], err))

    result = queue.Queue()

    def poll_result():
        try:
            out_file, err = result.get_nowait()
        except queue.Empty:
            win.after(120, poll_result)
            return
        win.after(200, lambda: finish(out_file, err))   # 等最後的記錄顯示完

    def finish(out_file, err):
        set_running(False)
        stopped = isinstance(err, RunStopped)
        ok = err is None and os.path.exists(out_file)
        set_phase("done" if ok else "failed")
        warned = "⚠" in log.get("1.0", "end")
        prog["color"] = ACCENT if ok else WARN
        if ok:
            prog["cur"] = 1.0
        spent = f"共用 {duration((prog['hold'] or time.monotonic()) - prog['start'])}"
        set_status("✓ 匯出完成，請查看處理記錄中的提醒（⚠）" if ok and warned else "✓ 匯出完成" if ok
                   else "已停止，匯出檔沒有變更" if stopped else "未完成，請查看處理記錄", ACCENT if ok else WARN, spent)
        if err is None and not ok:
            log.configure(state="normal")
            log.insert("end", f"\n[錯誤] 程式執行結束，但找不到輸出檔：{out_file}\n")
            log.configure(state="disabled")
        state["done"] = out_file if ok else None     # 顯示「開啟資料夾」
        refresh()
        if (warned or not ok) and not stopped:
            show_log(True)
        if not stopped:
            call_attention()

    def call_attention():
        """使用者正在看其他視窗時，讓工作列圖示閃爍提醒；不跳出訊息框，以免最小化時鎖住主視窗。"""
        if not sys.platform.startswith("win") or win.focus_displayof() is not None:
            return
        try:
            import ctypes
            from ctypes import wintypes

            class FlashInfo(ctypes.Structure):
                _fields_ = [("cbSize", wintypes.UINT), ("hwnd", wintypes.HWND), ("dwFlags", wintypes.DWORD),
                            ("uCount", wintypes.UINT), ("dwTimeout", wintypes.DWORD)]
            hwnd = int(win.wm_frame(), 16)
            info = FlashInfo(ctypes.sizeof(FlashInfo), hwnd, 0x2 | 0xC, 0, 0)       # 閃爍工作列，直到視窗回到前景
            ctypes.windll.user32.FlashWindowEx(ctypes.byref(info))
        except Exception:
            pass

    def open_result():
        if not open_folder(state["done"]):
            messagebox.showinfo("檔案位置", "無法自動開啟資料夾，請手動前往：\n"
                                        f"{os.path.dirname(os.path.abspath(state['done']))}")

    def on_run():
        files, out_file, mode = [f["path"] for f in state["files"]], out_var.get().strip(), MODES[mode_seg.get()]
        if not files:
            messagebox.showwarning("尚未選取檔案", "請先按「新增檔案」選取要匯入的 DataExport*.xlsx。")
            return
        if mode == "DATA_ONLY" and not os.path.exists(out_file):
            if not messagebox.askyesno("提示", "「僅更新資料與標題」需要已存在的匯出檔。\n"
                                             "目前該檔不存在，將自動改為建立全部頁籤。是否繼續？"):
                return
        elif mode == "DATA_ONLY" and state["targets"]:
            if not messagebox.askyesno("提示", "「僅更新資料與標題」會保留匯出檔內原有的目標值，您自訂的目標值不會套用。\n"
                                             "如需套用，請改選「重建所有頁籤」。\n\n仍要繼續嗎？"):
                return
        log.configure(state="normal"); log.delete("1.0", "end"); log.configure(state="disabled")
        prog.update(cur=0.0, tgt=0.0, stage="準備中", start=time.monotonic(), eta=None, color=ACCENT, hold=None)
        state["done"], state["control"] = None, RunControl()
        set_running(True)
        opts = {"keep": clean_keep_var.get(), "header": clean_header_var.get(), "qcol": clean_qcol_var.get(),
                "subitems": clean_sub_var.get(), "password": clean_pwd_var.get(),
                "save": clean_save_var.get(), "savedir": clean_savedir_var.get()}
        threading.Thread(target=worker, args=(files, out_file, mode, CLEANS[clean_seg.get()], opts, state["targets"],
                                               state["control"]),
                         daemon=True).start()
        poll_result()

    out_var.trace_add("write", sync_out)
    sync_out(); sync_mode(); sync_target(); sync_clean(); refresh_list()

    def on_close():
        if not state["running"] or messagebox.askyesno(
                "仍在產生中", "報表還沒產生完成，現在關閉會停止產生；若正在寫入檔案，檔案可能毀損。\n"
                              "建議先按「停止」再關閉。\n\n確定要直接關閉嗎？", default="no"):
            win.destroy()
    win.protocol("WM_DELETE_WINDOW", on_close)
    poll_log(); tick()
    win.mainloop()


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()             # 打包成 exe 後，背景產生程序由此進入
    launch()
