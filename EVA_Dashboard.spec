# -*- mode: python ; coding: utf-8 -*-
# ============================================================
# EVA 旅客滿意度儀表板 — PyInstaller 打包設定(單機免安裝、單一 .exe)
# 用法： pyinstaller --noconfirm EVA_Dashboard.spec
#       (或) python -m PyInstaller --noconfirm EVA_Dashboard.spec
# 產出： dist\EVA滿意度儀表板.exe
# 說明：pandas / numpy 改用 PyInstaller 內建掛勾自動處理(不再掃測試模組，
#       可避免 "No module named 'pytest'" 警告，並縮小體積)。
# ============================================================
from PyInstaller.utils.hooks import collect_all

# openpyxl 需要其資料檔，整包收集；build_dashboard(引擎)與 eva_gui(介面)在函式內才匯入，須明列；
# eva_gui/assets 為介面圖片
datas, binaries, hiddenimports = collect_all('openpyxl')
datas = datas + [('eva_gui/assets', 'eva_gui/assets')]
hiddenimports = hiddenimports + ['build_dashboard', 'eva_gui.window']

a = Analysis(
    ['EVA_儀表板GUI.py'],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    # 排除測試/未用的大型套件 → 去除警告、縮小體積
    excludes=['matplotlib', 'tkinter', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6.QtNetwork', 'PySide6.QtQml', 'PySide6.QtQuick',
              'PySide6.QtOpenGL', 'PySide6.QtPdf', 'pytest', '_pytest',
              'pandas.tests', 'numpy.tests', 'numpy.f2py.tests', 'test', 'tests'],
    noarchive=False,
)

# 只用到 Qt 的基本視窗元件：移除軟體 OpenGL、虛擬鍵盤、QML、PDF 等用不到的大型檔案，翻譯只留繁體中文
_UNUSED = ('opengl32sw', 'd3dcompiler', 'qt6quick', 'qt6qml', 'qt6pdf', 'qt6network', 'qt6opengl', 'qt6virtualkeyboard',
           'libqt6quick', 'libqt6qml', 'libqt6pdf', 'libqt6network', 'libqt6virtualkeyboard')


def _keep(entry):
    path = entry[0].replace('\\', '/').lower()
    if '/translations/' in path:
        return path.endswith('qtbase_zh_tw.qm')
    return not path.rsplit('/', 1)[-1].startswith(_UNUSED)


a.binaries = [e for e in a.binaries if _keep(e)]
a.datas = [e for e in a.datas if _keep(e)]
pyz = PYZ(a.pure)

exe = EXE(
    pyz, a.scripts, a.binaries, a.datas, [],
    name='EVA滿意度儀表板',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                     # 壓縮 Qt 的 DLL 會造成無法啟動
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,                 # 純 GUI；除錯時可暫改 True
    disable_windowed_traceback=False,
    icon='eva.ico',                # exe 圖示(置於與 .spec 同資料夾)；改用其他檔改此處
)
