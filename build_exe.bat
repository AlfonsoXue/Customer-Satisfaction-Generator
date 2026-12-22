@echo off
chcp 65001 >nul
REM ============================================================
REM  EVA 旅客滿意度儀表板 — 一鍵打包成單機免安裝執行檔
REM  需求：本機已安裝 Python 3.9+(僅「打包這台」需要；產出的 exe
REM        在其他電腦免裝 Python)。請把本檔與下列檔案放【同一資料夾】：
REM          - EVA_儀表板GUI.py      (主程式)
REM          - build_dashboard.py    (建表引擎，檔名不可改)
REM          - EVA_Dashboard.spec    (打包設定)
REM          - eva.ico               (exe 圖示，地球圖標)
REM  雙擊本檔即可，完成後到 dist\ 取 EVA滿意度儀表板.exe
REM ============================================================
cd /d "%~dp0"

set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY ( where py >nul 2>nul && set "PY=py" )
if not defined PY (
  echo [錯誤] 找不到 Python。請先安裝 Python 3.9+ 並於安裝時勾選 "Add Python to PATH"。
  pause & exit /b 1
)
echo 使用的 Python 指令： %PY%
echo.

if not exist "EVA_儀表板GUI.py"   ( echo [缺檔] EVA_儀表板GUI.py   & set MISS=1 )
if not exist "build_dashboard.py" ( echo [缺檔] build_dashboard.py & set MISS=1 )
if not exist "EVA_Dashboard.spec" ( echo [缺檔] EVA_Dashboard.spec & set MISS=1 )
if not exist "eva.ico"            echo [提醒] 找不到 eva.ico，將以無圖示打包(可日後補上)。
if defined MISS ( echo. & echo [錯誤] 上列必要檔案不在本資料夾，請放齊後再執行。 & pause & exit /b 1 )

echo [1/3] 安裝/更新打包工具與相依套件 ...
%PY% -m pip install --upgrade pip
%PY% -m pip install --upgrade pyinstaller pandas openpyxl pillow msoffcrypto-tool pywin32
if errorlevel 1 ( echo. & echo [錯誤] 套件安裝失敗，請確認可連網。 & pause & exit /b 1 )

echo.
echo [2/3] 開始打包(第一次較久，請耐心等候) ...
%PY% -m PyInstaller --noconfirm EVA_Dashboard.spec
if errorlevel 1 ( echo. & echo [錯誤] 打包失敗，請檢視上方訊息。 & pause & exit /b 1 )

echo.
echo [3/3] 完成！執行檔位置：
echo     %~dp0dist\EVA滿意度儀表板.exe
echo.
echo 可把該 exe 複製到任一台 Windows(免安裝)直接雙擊使用。
echo 程式不會自動建立任何資料夾；由使用者自行選取輸入檔與匯出路徑。
echo.
pause
