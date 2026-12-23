# -*- coding: utf-8 -*-
"""長榮航空 旅客滿意度互動儀表板產生器：啟動程式。

畫面在 eva_gui 套件，報表引擎為 build_dashboard.py；三者須放在同一資料夾。
背景產生程序會重新載入本檔，故介面套件只在真正開啟視窗時才匯入。
"""
import multiprocessing

if __name__ == "__main__":
    multiprocessing.freeze_support()             # 打包成 exe 後，背景產生程序由此進入
    from eva_gui.window import launch
    launch()
