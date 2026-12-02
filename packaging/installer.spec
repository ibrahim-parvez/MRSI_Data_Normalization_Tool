# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for MRSI DNT Setup, the standalone installer.

Build it with ``python packaging/build.py installer``. This is the small
app end users download first; it checks the computer, fetches a release
from GitHub and installs it (src/utils/installer/). Single file on both
platforms, since nothing ever updates it in place.
"""

import sys
from pathlib import Path

PROJECT_ROOT = Path(SPECPATH).parent

# Setup has no version of its own: it is republished only when it changes
# (installer.yml), and always installs whichever app version the user picks.
sys.path.insert(0, SPECPATH)
from specutil import min_macos
ASSETS = PROJECT_ROOT / "assets" / "images"

IS_MACOS = sys.platform == "darwin"

APP_NAME = "MRSI_DNT_Installer"
BUNDLE_ID = "ca.mcmaster.mrsi.dnt.installer"

icon = str(ASSETS / ("logo.icns" if IS_MACOS else "logo.ico"))

a = Analysis(
    [str(PROJECT_ROOT / "src" / "utils" / "installer" / "installer.py")],
    pathex=[str(PROJECT_ROOT / "src")],
    binaries=[],
    datas=[(str(ASSETS), "assets/images")],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    # Setup never touches the data stack; keep it out so the download stays small.
    excludes=["pandas", "numpy", "matplotlib", "xlwings", "openpyxl", "tkinter"],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=APP_NAME,
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=(
        str(PROJECT_ROOT / "packaging" / "entitlements.plist") if IS_MACOS else None
    ),
    icon=icon,
)

if IS_MACOS:
    # Setup installs into /Applications by default, but the user may pick any
    # folder, and it removes copies older installers left on the Desktop.
    # Desktop, Documents and Downloads are all behind TCC, and macOS only
    # prompts for them if the bundle says why it wants in - without these
    # strings the write is refused and the install half-fails.
    info_plist = {
        "NSDesktopFolderUsageDescription": (
            "The installer needs access to install the MRSI Data Normalization "
            "Tool into the folder you choose on your Desktop."
        ),
        "NSDocumentsFolderUsageDescription": (
            "The installer needs access to install the MRSI Data Normalization "
            "Tool into the folder you choose in Documents."
        ),
        "NSDownloadsFolderUsageDescription": (
            "The installer needs access to install the MRSI Data Normalization "
            "Tool into the folder you choose in Downloads."
        ),
        "NSHighResolutionCapable": True,
        "LSMinimumSystemVersion": min_macos(),
        "CFBundleDisplayName": "MRSI DNT Setup",
    }

    app = BUNDLE(
        exe,
        name=f"{APP_NAME}.app",
        icon=icon,
        bundle_identifier=BUNDLE_ID,
        info_plist=info_plist,
    )
