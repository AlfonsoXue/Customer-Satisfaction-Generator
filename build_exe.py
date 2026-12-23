# -*- coding: utf-8 -*-
"""EVA 旅客滿意度儀表板 — 打包成單機免安裝 .exe(由 build_exe.bat 呼叫，也可直接執行)。"""
import os
import subprocess
import sys

REQUIRED = ["EVA_儀表板GUI.py", "build_dashboard.py", "EVA_Dashboard.spec", "eva.ico",
            *(f"eva_gui/{f}" for f in ("__init__.py", "window.py", "panels.py", "widgets.py", "matrix.py", "dialogs.py", "runner.py")),
            *(f"eva_gui/assets/{f}" for f in ("background.jpg", "icon.png", "logo.png")),
            *(f"eva_gui/assets/{f}.svg" for f in ("alert", "check", "clean", "file", "folder", "info", "loader", "log", "mode", "out",
                                                  "pause", "plus", "stop", "target", "x"))]
MIN_PYTHON = (3, 10)                         # PySide6 的最低需求
PACKAGES = ["pyinstaller", "pandas", "openpyxl==3.1.5", "pillow", "msoffcrypto-tool",
            "PySide6-Essentials==6.12.1"]          # 固定版本：介面套件影響畫面與打包內容；明細快速寫出依賴 openpyxl 內部寫檔流程
if os.name == "nt":
    PACKAGES.append("pywin32")


def main():
    here = os.path.dirname(os.path.abspath(__file__))
    os.chdir(here)
    print(f"使用的 Python：{sys.executable}（{sys.version.split()[0]}）\n", flush=True)

    if sys.version_info < MIN_PYTHON:
        print(f"[錯誤] 需要 Python {MIN_PYTHON[0]}.{MIN_PYTHON[1]} 以上版本，請至 python.org 安裝新版後再執行。")
        return 1

    missing = [f for f in REQUIRED if not os.path.exists(f)]
    if missing:
        for f in missing:
            print(f"[缺檔] {f}")
        print(f"\n[錯誤] 上列檔案不在資料夾 {here}，請放齊後再執行。")
        return 1

    print("[1/3] 安裝/更新打包工具與相依套件 ...", flush=True)
    if subprocess.call([sys.executable, "-m", "pip", "install", "--upgrade", *PACKAGES]):
        print("\n[錯誤] 套件安裝失敗，請確認可連網並檢視上方訊息。")
        return 1

    print("\n[2/3] 開始打包(第一次較久，請耐心等候) ...", flush=True)
    if subprocess.call([sys.executable, "-m", "PyInstaller", "--noconfirm", "EVA_Dashboard.spec"]):
        print("\n[錯誤] 打包失敗，請檢視上方訊息。")
        return 1

    print("\n[3/3] 完成！執行檔位置：")
    print("    " + os.path.join(here, "dist", "EVA滿意度儀表板.exe"))
    print("\n可把該 exe 複製到任一台 Windows(免安裝)直接雙擊使用。")
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        try:
            _s.reconfigure(errors="replace")     # 主控台無法顯示的字元以 ? 代替，不中斷
        except Exception:
            pass
    sys.exit(main())
