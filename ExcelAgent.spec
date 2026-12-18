# PyInstaller build file. Build with:  pyinstaller --noconfirm ExcelAgent.spec
import sys
from PyInstaller.utils.hooks import collect_submodules, collect_data_files

app_name = "Excel Agent"
version = "1.3.1"

datas = [
    ("ui/index.html", "ui"), ("ui/app.css", "ui"), ("ui/app.js", "ui"),
    ("ui/fonts/Outfit.woff2", "ui/fonts"), ("ui/fonts/OFL-NOTE.txt", "ui/fonts"),
    ("assets/icon.png", "assets"),
]
datas += collect_data_files("openpyxl")
hidden = (collect_submodules("keyring.backends") + collect_submodules("odf") +
          ["xlrd", "openpyxl.cell._writer", "pandas.io.excel._odfreader"])

a = Analysis(
    ["launcher.py"],
    pathex=["."],
    datas=datas,
    hiddenimports=hidden,
    excludes=["tkinter", "matplotlib", "PyQt5", "PyQt6", "PySide2", "PySide6", "IPython", "pytest"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz, a.scripts, [],
    exclude_binaries=True,
    name="ExcelAgent",
    console=False,          # no console window
    icon="assets/icon.ico" if sys.platform == "win32" else "assets/icon.png",
    upx=False,
)
coll = COLLECT(exe, a.binaries, a.datas, name="ExcelAgent", upx=False)

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name=f"{app_name}.app",
        icon="assets/icon.png",
        bundle_identifier="com.excelagent.app",
        version=version,
        info_plist={
            "CFBundleName": app_name,
            "CFBundleDisplayName": app_name,
            "CFBundleShortVersionString": version,
            "NSHighResolutionCapable": True,
            "LSMinimumSystemVersion": "11.0",
        },
    )
