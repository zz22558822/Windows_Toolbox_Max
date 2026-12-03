# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 打包設定，對應原本的 Nuitka onefile 指令。
# 用法：pyinstaller Windows_Toolbox_Max.spec --distpath build --workpath build\work --noconfirm --clean

# 對應 --noinclude-qt-plugins：不打包用不到的 Qt 外掛
EXCLUDE_QT_PLUGINS = ("tls", "networkinformation", "generic", "iconengines")
# 對應 --noinclude-dlls：Qt 軟體 OpenGL 與著色器編譯器（只有 QtQuick / 3D 才會用到）
EXCLUDE_DLLS = ("opengl32sw.dll", "d3dcompiler_47.dll")
# 程式有載入 qtbase_zh_TW / qt_zh_TW，其餘語言的翻譯檔用不到
KEEP_TRANSLATIONS = ("qtbase_zh_TW.qm", "qt_zh_TW.qm")


def _norm(path):
    return str(path).replace("\\", "/").lower()


def keep_binary(entry):
    name = _norm(entry[0])
    base = name.rsplit("/", 1)[-1]
    if base in EXCLUDE_DLLS:
        return False
    return not any(f"/plugins/{p}/" in name for p in EXCLUDE_QT_PLUGINS)


def keep_data(entry):
    name = _norm(entry[0])
    if "/translations/" in name and name.endswith(".qm"):
        return name.rsplit("/", 1)[-1] in [t.lower() for t in KEEP_TRANSLATIONS]
    return True


a = Analysis(
    ["Windows_Toolbox_Max.py"],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    runtime_hooks=[],
    # 對應 --nofollow-import-to，另外排除程式沒用到的 Qt 模組
    excludes=["tkinter", "unittest", "pydoc", "distutils", "setuptools", "pip", "test",
              "PyQt6.QtNetwork", "PyQt6.QtQml", "PyQt6.QtQuick", "PyQt6.QtSvg", "PyQt6.QtPdf",
              "PyQt6.QtWebEngineCore", "PyQt6.QtMultimedia", "PyQt6.QtOpenGL", "PyQt6.QtSql",
              "PyQt6.QtTest", "PyQt6.QtDesigner", "PyQt6.QtBluetooth", "PyQt6.QtNfc"],
    noarchive=False,
    optimize=2,          # 對應 no_docstrings + no_asserts
)
a.binaries = [b for b in a.binaries if keep_binary(b)]
a.datas = [d for d in a.datas if keep_data(d)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Windows_Toolbox_Max",     # 輸出檔名 Windows_Toolbox_Max.exe
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,                      # 不用 UPX：Qt 的 DLL 壓縮後容易出問題，也容易被防毒誤判
    runtime_tmpdir=None,
    console=False,                  # 對應 --windows-console-mode=disable
    disable_windowed_traceback=False,
    icon="LOGO.ico",                # 對應 --windows-icon-from-ico
    version="ver.txt",              # 對應 company / product / version / description / copyright
)
