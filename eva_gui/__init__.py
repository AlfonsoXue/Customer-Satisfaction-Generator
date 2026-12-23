# -*- coding: utf-8 -*-
"""旅客滿意度互動儀表板產生器 — PySide6 介面。

  window.py   主視窗：設定區、執行區、狀態切換
  panels.py   目標值設定、資料清理設定、關於本程式
  widgets.py  背景、卡片、進度條等元件與共用樣式
  matrix.py   處理記錄的代碼瀑布效果
  runner.py   在背景程序執行引擎、暫停/停止(不依賴介面套件)
"""
APP_TITLE = "旅客滿意度互動儀表板產生器"
APP_SUBTITLE = "EVA AIR  Passenger Satisfaction Interactive Dashboard Builder"
APP_VER = "v4.0.0-beta7"
APP_DATE = "2026-12-23"       # 最後更新日；發布新版時與 APP_VER 一併更新
APP_DEPT = "運航管理部客運運務課"

# 公司共用的滿意度資料庫：匯出檔與清理檔的預設位置
DATABASE = r"\\omdfile\omd\PMS\17.WS服務檢討會-顧客滿意度與OCSS\01 全球滿意度彙整\01 顧客滿意度統計\滿意度資料庫"
OUTPUT_FILE = DATABASE + r"\EVA_旅客滿意度互動分析.xlsx"
CLEAN_DIR = DATABASE + r"\RAW DATA"
