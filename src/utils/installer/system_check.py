"""Can this computer run the MRSI Data Normalization Tool?

Pure Python with no Qt, so the installer can run it on a background thread
and packaging/release.py can import the same minimums at build time.

The minimums below are what the released builds really need, not a wish:

* macOS: the bundled Qt libraries are compiled for macOS 14.4 and later, and
  the build is Apple Silicon only (GitHub's macos-latest runners are arm64).
  ``release.py package`` reads the highest minimum out of every binary in the
  freshly built .app and fails the release if it exceeds MIN_MACOS, so a
  dependency bump can never silently ship an app that will not open.
* Windows: Qt 6 needs 64-bit Windows 10 version 1809 (build 17763) or newer.
  Windows 11 on ARM runs the x64 build under emulation; Windows 10 on ARM
  cannot.
"""

import ctypes
import os
import platform
import shutil
import subprocess
import sys

MIN_MACOS = (14, 4)
MIN_WINDOWS_BUILD = 17763          # Windows 10 version 1809
WINDOWS_11_BUILD = 22000
RECOMMENDED_RAM_GB = 4

# Check outcomes, from best to worst. FAIL blocks installing.
PASS, WARN, FAIL = "pass", "warn", "fail"


class Check:
    """One line in the requirements list."""

    def __init__(self, name, status, detail, required=True):
        self.name = name
        self.status = status
        self.detail = detail
        self.required = required

    @property
    def blocks_install(self):
        return self.required and self.status == FAIL

    def __repr__(self):
        return f"Check({self.name!r}, {self.status!r}, {self.detail!r})"


def _version_text(parts):
    return ".".join(str(p) for p in parts)


# ---------------------------------------------------------------- platform

def macos_version():
    """(major, minor, patch) of the running macOS."""
    text = platform.mac_ver()[0] or "0"
    parts = [int(p) for p in text.split(".") if p.isdigit()]
    return tuple((parts + [0, 0, 0])[:3])


def _mac_is_apple_silicon():
    """True on an M-series Mac, even when this process runs under Rosetta."""
    if platform.machine() == "arm64":
        return True
    try:
        out = subprocess.run(["sysctl", "-n", "hw.optional.arm64"],
                             capture_output=True, text=True, timeout=5).stdout
        return out.strip() == "1"
    except Exception:
        return False


def windows_build():
    """Windows build number, e.g. 22631. Reads the real value from the
    kernel: platform.release() can report 10 on Windows 11."""
    try:
        return sys.getwindowsversion().build
    except Exception:
        return 0


def _windows_architecture():
    """'AMD64', 'ARM64' or 'x86' for the machine, not this process."""
    for key in ("PROCESSOR_ARCHITEW6432", "PROCESSOR_ARCHITECTURE"):
        value = os.environ.get(key)
        if value:
            return value.upper()
    return platform.machine().upper()


def check_operating_system():
    if sys.platform == "darwin":
        current = macos_version()
        name = f"macOS {_version_text(current[:2] if current[2] == 0 else current)}"
        if current[:2] >= MIN_MACOS:
            return Check("Operating system", PASS, name)
        return Check("Operating system", FAIL,
                     f"{name} is too old. macOS {_version_text(MIN_MACOS)} or newer is "
                     "required; update it in System Settings > General > Software Update.")

    if sys.platform == "win32":
        build = windows_build()
        name = f"Windows {'11' if build >= WINDOWS_11_BUILD else '10'} (build {build})"
        if build >= MIN_WINDOWS_BUILD:
            return Check("Operating system", PASS, name)
        return Check("Operating system", FAIL,
                     f"Build {build} is too old. Windows 10 version 1809 or newer is required.")

    return Check("Operating system", FAIL,
                 f"{platform.system() or sys.platform} is not supported. "
                 "The tool runs on Windows and macOS.")


def check_architecture():
    if sys.platform == "darwin":
        if _mac_is_apple_silicon():
            return Check("Processor", PASS, "Apple Silicon")
        return Check("Processor", FAIL,
                     "This Mac has an Intel processor. The tool is built for "
                     "Apple Silicon (M1 or newer) only.")

    if sys.platform == "win32":
        arch = _windows_architecture()
        if arch == "AMD64":
            return Check("Processor", PASS, "64-bit (x64)")
        if arch == "ARM64":
            if windows_build() >= WINDOWS_11_BUILD:
                return Check("Processor", WARN,
                             "ARM64. The tool will run under Windows' x64 emulation, "
                             "a little slower than on an Intel or AMD PC.")
            return Check("Processor", FAIL,
                         "ARM64 on Windows 10, which cannot run 64-bit Intel apps. "
                         "Windows 11 is required on this PC.")
        return Check("Processor", FAIL,
                     "32-bit Windows is not supported. A 64-bit PC is required.")

    return Check("Processor", FAIL, platform.machine() or "Unknown")


# ---------------------------------------------------------------- hardware

def total_memory_bytes():
    try:
        if sys.platform == "darwin":
            out = subprocess.run(["sysctl", "-n", "hw.memsize"],
                                 capture_output=True, text=True, timeout=5).stdout
            return int(out.strip())
        if sys.platform == "win32":
            class MEMORYSTATUSEX(ctypes.Structure):
                _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                            ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                            ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                            ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                            ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]
            status = MEMORYSTATUSEX()
            status.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
            if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
                return int(status.ullTotalPhys)
    except Exception:
        pass
    return 0


def check_memory():
    total = total_memory_bytes()
    if not total:
        return Check("Memory", WARN, "Could not be determined.", required=False)
    gb = total / 1024 ** 3
    if gb + 0.25 >= RECOMMENDED_RAM_GB:   # 4 GB machines report a little under 4
        return Check("Memory", PASS, f"{gb:.0f} GB", required=False)
    return Check("Memory", WARN,
                 f"{gb:.1f} GB. {RECOMMENDED_RAM_GB} GB or more is recommended for "
                 "large workbooks.", required=False)


def check_disk_space(folder, needed_bytes):
    """Free space where the app is going. `folder` may not exist yet, so
    measure the nearest parent that does."""
    probe = os.path.abspath(folder or os.path.expanduser("~"))
    while probe and not os.path.exists(probe):
        parent = os.path.dirname(probe)
        if parent == probe:
            break
        probe = parent
    try:
        free = shutil.disk_usage(probe).free
    except OSError:
        return Check("Disk space", WARN, "Could not be determined.")
    free_text = f"{free / 1024 ** 3:.1f} GB free"
    if not needed_bytes:
        return Check("Disk space", PASS, free_text)
    needed_text = f"{needed_bytes / 1024 ** 2:.0f} MB"
    if free >= needed_bytes:
        return Check("Disk space", PASS, f"{free_text} ({needed_text} needed)")
    return Check("Disk space", FAIL,
                 f"Only {free / 1024 ** 2:.0f} MB free on this drive; {needed_text} needed.")


# ---------------------------------------------------------------- software

def excel_installed():
    if sys.platform == "darwin":
        candidates = ["/Applications/Microsoft Excel.app",
                      os.path.expanduser("~/Applications/Microsoft Excel.app")]
        if any(os.path.isdir(p) for p in candidates):
            return True
        try:
            out = subprocess.run(
                ["mdfind", "kMDItemCFBundleIdentifier == 'com.microsoft.Excel'"],
                capture_output=True, text=True, timeout=5).stdout
            return bool(out.strip())
        except Exception:
            return False
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"):
                return True
        except OSError:
            return False
    return False


def check_excel():
    if excel_installed():
        return Check("Microsoft Excel", PASS, "Installed", required=False)
    return Check("Microsoft Excel", WARN,
                 "Not found. The tool needs Excel to recalculate workbooks; you can "
                 "install the tool now and add Excel later.", required=False)


def run_all():
    """The checks that do not depend on the network or the chosen folder."""
    return [check_operating_system(), check_architecture(), check_memory(), check_excel()]
