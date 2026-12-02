"""Helpers shared by app.spec and installer.spec.

PyInstaller executes the .spec files with packaging/ as SPECPATH; both add
it to sys.path and import this module.
"""

import re
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
PUBLISHER = "McMaster Research Group for Stable Isotopologues"


def app_version():
    """src/version.py is the single source; the release workflow stamps it
    before building."""
    return re.search(
        r'^__version__ = "([^"]+)"',
        (PROJECT_ROOT / "src" / "version.py").read_text(encoding="utf-8"),
        re.MULTILINE,
    ).group(1)


def min_macos():
    """The oldest macOS the build supports, from the installer's own
    requirement check, so Finder and Setup agree. e.g. '14.4'."""
    sys.path.insert(0, str(PROJECT_ROOT / "src"))
    try:
        from utils.installer.system_check import MIN_MACOS
    finally:
        sys.path.pop(0)
    return ".".join(map(str, MIN_MACOS))


def windows_version_info(file_name, description, version):
    """A Windows version resource. It is what Explorer shows under
    Properties > Details, and what Setup reads to tell which version is
    already installed. Returns None off Windows."""
    if sys.platform != "win32":
        return None
    from PyInstaller.utils.win32.versioninfo import (
        FixedFileInfo, StringFileInfo, StringStruct, StringTable, VarFileInfo,
        VarStruct, VSVersionInfo)

    numbers = tuple(int(p) for p in version.split(".")) + (0,)
    return VSVersionInfo(
        ffi=FixedFileInfo(filevers=numbers, prodvers=numbers, mask=0x3F, flags=0x0,
                          OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
        kids=[
            StringFileInfo([StringTable("040904B0", [
                StringStruct("CompanyName", PUBLISHER),
                StringStruct("FileDescription", description),
                StringStruct("FileVersion", version),
                StringStruct("InternalName", file_name),
                StringStruct("OriginalFilename", f"{file_name}.exe"),
                StringStruct("ProductName", "MRSI Data Normalization Tool"),
                StringStruct("ProductVersion", version),
            ])]),
            VarFileInfo([VarStruct("Translation", [0x0409, 0x04B0])]),
        ],
    )
