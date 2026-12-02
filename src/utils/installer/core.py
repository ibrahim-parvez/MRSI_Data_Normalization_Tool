"""Everything the installer does, without any windows.

The Qt front end (ui.py) runs these functions on worker threads, and
packaging/release.py runs them headless in CI (``installer-test``) to check a
real install and uninstall on Windows and macOS runners. Keeping them free of
Qt is what makes that second use possible.

Where things go
---------------
Windows   %LOCALAPPDATA%\\Programs\\MRSI Data Normalization Tool\\
              MRSI Data Normalization Tool.exe
              uninstall.ps1
          plus a Start menu shortcut, an optional Desktop shortcut, and an
          entry in Settings > Apps so it can be removed like any other app.
          Per user, so no administrator prompt, and the in-app updater can
          always replace the .exe.

macOS     /Applications/MRSI Data Normalization Tool.app
          (~/Applications when /Applications is not writable for this user)

Older installers dropped the app on the Desktop. Those copies are found and,
if the user agrees, removed once the new install has succeeded.
"""

import hashlib
import os
import plistlib
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime

import requests

from version import parse_version

APP_NAME = "MRSI Data Normalization Tool"
PUBLISHER = "McMaster Research Group for Stable Isotopologues"
GITHUB_REPO = "ibrahim-parvez/MRSI_Data_Normalization_Tool"
REPO_URL = f"https://github.com/{GITHUB_REPO}"
RELEASES_API = f"https://api.github.com/repos/{GITHUB_REPO}/releases"

# The app file each release carries. Must match packaging/release.py and
# utils/updater.py; renaming them breaks updating for existing installs.
APP_ASSET_NAMES = {
    "win32": "MRSI.Data.Normalization.Tool.exe",
    "darwin": "MRSI.Data.Normalization.Tool.app.zip",
}

WINDOWS_EXE = f"{APP_NAME}.exe"
MAC_BUNDLE = f"{APP_NAME}.app"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\MRSI_DNT"
UNINSTALL_SCRIPT = "uninstall.ps1"
SHORTCUT_NAME = f"{APP_NAME}.lnk"

USER_AGENT = "MRSI-DNT-Installer"


class InstallError(Exception):
    """A failure with a message fit to show the user as is."""


class Cancelled(Exception):
    """The user pressed Cancel."""


# ====================================================================
# Releases
# ====================================================================

class Release:
    """One published version that has a file for this computer."""

    def __init__(self, data, asset):
        self.tag = data["tag_name"]
        self.version = parse_version(self.tag)
        self.title = data.get("name") or self.tag
        self.notes = (data.get("body") or "").strip()
        self.url = asset["browser_download_url"]
        self.size = int(asset.get("size") or 0)
        digest = asset.get("digest") or ""
        self.sha256 = digest.split(":", 1)[1] if digest.startswith("sha256:") else ""
        published = data.get("published_at") or ""
        try:
            self.published = datetime.strptime(published[:10], "%Y-%m-%d")
        except ValueError:
            self.published = None

    @property
    def version_text(self):
        return ".".join(map(str, self.version))

    @property
    def date_text(self):
        return self.published.strftime("%b %d, %Y").replace(" 0", " ") if self.published else ""

    def space_needed(self):
        """Bytes to reserve on the target drive: the download plus what it
        unpacks to (a Mac .app is roughly 2.3x its zip), with headroom."""
        factor = 3.5 if sys.platform == "darwin" else 1.2
        return int(self.size * factor) + 50 * 1024 ** 2

    def __repr__(self):
        return f"Release({self.tag})"


def pick_app_asset(assets, platform=sys.platform):
    """This platform's app file in a release, or None. Never an installer."""
    wanted = APP_ASSET_NAMES.get(platform)
    if not wanted:
        return None
    for asset in assets:
        if asset.get("name") == wanted:
            return asset
    suffix = ".exe" if platform == "win32" else ".app.zip"
    for asset in assets:
        name = asset.get("name", "").lower()
        if name.endswith(suffix) and "installer" not in name:
            return asset
    return None


def fetch_releases(timeout=15):
    """Every installable version for this computer, newest first."""
    try:
        response = requests.get(
            RELEASES_API, params={"per_page": 100}, timeout=timeout,
            headers={"Accept": "application/vnd.github+json", "User-Agent": USER_AGENT})
    except requests.exceptions.SSLError:
        raise InstallError("A secure connection to GitHub could not be made. If you are on a "
                           "university or work network, a firewall may be blocking it.")
    except requests.exceptions.RequestException:
        raise InstallError("Could not reach GitHub. Check your internet connection and try again.")

    if response.status_code == 403 and response.headers.get("X-RateLimit-Remaining") == "0":
        reset = response.headers.get("X-RateLimit-Reset")
        wait = ""
        if reset and reset.isdigit():
            wait = f" Try again in about {max(1, (int(reset) - int(time.time())) // 60 + 1)} minutes."
        raise InstallError("GitHub has temporarily limited downloads from this network." + wait)
    if response.status_code != 200:
        raise InstallError(f"GitHub returned an error ({response.status_code}). Try again shortly.")

    releases = []
    for data in response.json():
        if data.get("draft") or data.get("prerelease") or not parse_version(data.get("tag_name")):
            continue
        asset = pick_app_asset(data.get("assets", []))
        if asset:
            releases.append(Release(data, asset))
    releases.sort(key=lambda r: r.version, reverse=True)
    if not releases:
        raise InstallError("No version of the tool is available for this computer yet.")
    return releases


# ====================================================================
# Locations
# ====================================================================

def _windows_known_folder(csidl):
    """A shell folder such as the Desktop. Asks Windows rather than guessing,
    since OneDrive and company policy often move the Desktop."""
    import ctypes
    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf) == 0:
        return buf.value
    return None


def desktop_dir():
    if sys.platform == "win32":
        found = _windows_known_folder(0x0010)  # CSIDL_DESKTOPDIRECTORY
        if found:
            return found
    return os.path.join(os.path.expanduser("~"), "Desktop")


def start_menu_dir():
    return _windows_known_folder(0x0002) or os.path.join(  # CSIDL_PROGRAMS
        os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs")


def default_install_dir():
    """The folder the app goes into (Windows) or next to (macOS)."""
    if sys.platform == "win32":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser(r"~\AppData\Local")
        return os.path.join(base, "Programs", APP_NAME)
    if os.access("/Applications", os.W_OK):
        return "/Applications"
    return os.path.join(os.path.expanduser("~"), "Applications")


def normalize_install_dir(folder):
    """On Windows the app always gets a folder of its own, so uninstalling
    can never touch anything else: picking C:\\Tools gives C:\\Tools\\<APP_NAME>."""
    folder = os.path.abspath(os.path.expanduser(folder.strip()))
    if sys.platform == "win32" and os.path.basename(folder.rstrip("\\/")).lower() != APP_NAME.lower():
        folder = os.path.join(folder, APP_NAME)
    return folder


def app_path(install_dir):
    name = WINDOWS_EXE if sys.platform == "win32" else MAC_BUNDLE
    return os.path.join(install_dir, name)


def folder_writable(folder):
    """Can we create files in `folder` (or the nearest parent that exists)?"""
    probe = os.path.abspath(folder)
    while not os.path.exists(probe):
        parent = os.path.dirname(probe)
        if parent == probe:
            return False
        probe = parent
    try:
        fd, path = tempfile.mkstemp(prefix=".mrsi_write_test_", dir=probe)
        os.close(fd)
        os.remove(path)
        return True
    except OSError:
        return False


# ====================================================================
# Finding what is already installed
# ====================================================================

class Installation:
    def __init__(self, path, version=None, legacy=False):
        self.path = path
        self.version = version
        self.legacy = legacy     # left on the Desktop by the old installer

    @property
    def folder(self):
        return os.path.dirname(self.path)

    @property
    def version_text(self):
        return "v" + ".".join(map(str, self.version)) if self.version else "unknown version"

    def __repr__(self):
        return f"Installation({self.path!r}, {self.version_text}, legacy={self.legacy})"


def _windows_file_version(path):
    """(major, minor, patch) from an .exe's version resource, or None."""
    try:
        import ctypes
        from ctypes import wintypes
        api = ctypes.windll.version
        size = api.GetFileVersionInfoSizeW(path, None)
        if not size:
            return None
        buf = ctypes.create_string_buffer(size)
        if not api.GetFileVersionInfoW(path, 0, size, buf):
            return None
        pointer, length = ctypes.c_void_p(), wintypes.UINT()
        if not api.VerQueryValueW(buf, "\\", ctypes.byref(pointer), ctypes.byref(length)):
            return None

        class FixedFileInfo(ctypes.Structure):
            _fields_ = [(n, wintypes.DWORD) for n in (
                "signature", "struc_version", "file_ms", "file_ls", "product_ms",
                "product_ls", "flags_mask", "flags", "os", "type", "subtype",
                "date_ms", "date_ls")]

        info = FixedFileInfo.from_address(pointer.value)
        version = (info.file_ms >> 16, info.file_ms & 0xFFFF, info.file_ls >> 16)
        return version if any(version) else None
    except Exception:
        return None


def _registry_values():
    """The Settings > Apps entry this installer writes, as a dict."""
    if sys.platform != "win32":
        return {}
    try:
        import winreg
        values = {}
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as key:
            index = 0
            while True:
                try:
                    name, value, _ = winreg.EnumValue(key, index)
                except OSError:
                    break
                values[name] = value
                index += 1
        return values
    except OSError:
        return {}


def installed_version(path):
    if sys.platform == "darwin":
        try:
            with open(os.path.join(path, "Contents", "Info.plist"), "rb") as f:
                return parse_version(plistlib.load(f).get("CFBundleShortVersionString"))
        except Exception:
            return None
    version = _windows_file_version(path)
    if version is None:
        # Builds before the version resource existed: trust the Apps entry,
        # but only if it describes this very file.
        values = _registry_values()
        if os.path.normcase(values.get("DisplayIcon", "")) == os.path.normcase(path):
            version = parse_version(values.get("DisplayVersion"))
    return version


def find_installation():
    """The current install, preferring the registered/standard location."""
    candidates = []
    if sys.platform == "win32":
        location = _registry_values().get("InstallLocation")
        if location:
            candidates.append(app_path(location))
        candidates.append(app_path(default_install_dir()))
    else:
        candidates += [app_path("/Applications"),
                       app_path(os.path.join(os.path.expanduser("~"), "Applications"))]
    for path in candidates:
        if os.path.exists(path):
            return Installation(path, installed_version(path))
    return None


def find_legacy_copies():
    """Copies the old installer left on the Desktop."""
    desktop = desktop_dir()
    if sys.platform == "win32":
        names = [WINDOWS_EXE, APP_ASSET_NAMES["win32"],
                 os.path.join(APP_NAME, WINDOWS_EXE)]
    else:
        names = [MAC_BUNDLE]
    found = []
    for name in names:
        path = os.path.join(desktop, name)
        if os.path.exists(path):
            found.append(Installation(path, installed_version(path), legacy=True))
    return found


def is_running(path):
    """Is the app at `path` open right now?"""
    try:
        if sys.platform == "win32":
            out = subprocess.run(
                ["tasklist", "/FI", f"IMAGENAME eq {os.path.basename(path)}", "/FO", "CSV", "/NH"],
                capture_output=True, text=True, timeout=10,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
            return os.path.basename(path).lower() in out.lower()
        executable = os.path.join(path, "Contents", "MacOS", APP_NAME)
        return subprocess.run(["pgrep", "-f", executable], capture_output=True,
                              timeout=10).returncode == 0
    except Exception:
        return False


# ====================================================================
# Download
# ====================================================================

def download(release, folder, progress=None, cancelled=None):
    """Download `release` into `folder` and verify it. Returns the file path.

    `progress(done_bytes, total_bytes, bytes_per_second)` is called as data
    arrives; `cancelled()` is polled and aborts with Cancelled when true.
    A partial or corrupt file is always deleted, never returned.
    """
    os.makedirs(folder, exist_ok=True)
    final = os.path.join(folder, APP_ASSET_NAMES[sys.platform] + ".download")
    part = final + ".part"
    sha = hashlib.sha256()
    done = 0
    try:
        try:
            response = requests.get(release.url, stream=True, timeout=30,
                                    headers={"User-Agent": USER_AGENT})
            response.raise_for_status()
        except requests.exceptions.RequestException:
            raise InstallError("The download could not be started. Check your internet "
                               "connection and try again.")

        total = int(response.headers.get("content-length") or 0) or release.size
        started = window_start = time.monotonic()
        window_bytes = 0
        speed = 0.0
        with open(part, "wb") as f:
            try:
                for chunk in response.iter_content(chunk_size=256 * 1024):
                    if cancelled and cancelled():
                        raise Cancelled()
                    f.write(chunk)
                    sha.update(chunk)
                    done += len(chunk)
                    window_bytes += len(chunk)
                    now = time.monotonic()
                    if now - window_start >= 0.5:
                        current = window_bytes / (now - window_start)
                        speed = current if not speed else speed * 0.6 + current * 0.4
                        window_start, window_bytes = now, 0
                    if progress:
                        progress(done, total, speed or done / max(now - started, 1e-3))
            except requests.exceptions.RequestException:
                raise InstallError("The connection dropped during the download. Try again.")

        expected = release.size or total
        if expected and done != expected:
            raise InstallError(f"The download was incomplete ({done:,} of {expected:,} bytes). "
                               "Try again.")
        if release.sha256 and sha.hexdigest() != release.sha256:
            raise InstallError("The downloaded file did not match the published checksum, "
                               "so it was discarded. Try again.")
        os.replace(part, final)
        return final
    except BaseException:
        for path in (part, final):
            try:
                os.remove(path)
            except OSError:
                pass
        raise


# ====================================================================
# Install
# ====================================================================

def install(release, downloaded, install_dir, step=None,
            desktop_shortcut=True, register=True, remove_legacy=()):
    """Put the verified download in place and return the app's path.

    The existing app, if any, is moved aside rather than deleted, and put
    back if anything fails, so a failed install never leaves the user with
    no app at all. `step(text)` reports progress for the UI.
    """
    step = step or (lambda text: None)
    target = app_path(install_dir)
    try:
        os.makedirs(install_dir, exist_ok=True)
        if os.path.exists(target) and is_running(target):
            raise InstallError("The tool is open. Close it, then try again.")

        step("Installing…")
        if sys.platform == "win32":
            _swap_in(downloaded, target)
        else:
            _install_mac_bundle(downloaded, install_dir, target)
    finally:
        # Whatever happened, the download has served its purpose.
        if os.path.isfile(downloaded):
            try:
                os.remove(downloaded)
            except OSError:
                pass

    if sys.platform == "win32":
        step("Creating shortcuts…")
        _write_uninstall_script(install_dir)
        try:
            _create_shortcut(os.path.join(start_menu_dir(), SHORTCUT_NAME), target)
            desktop_link = os.path.join(desktop_dir(), SHORTCUT_NAME)
            if desktop_shortcut:
                _create_shortcut(desktop_link, target)
            elif os.path.exists(desktop_link):
                os.remove(desktop_link)
        except Exception as exc:
            # The app itself is installed and works; a missing shortcut is
            # not worth failing over.
            print(f"Shortcut creation failed: {exc}", file=sys.stderr)
        if register:
            step("Registering with Windows…")
            register_uninstall(install_dir, release.version_text,
                               max(release.size // 1024, 1))

    for old in remove_legacy:
        if os.path.normcase(os.path.abspath(old.path)) == os.path.normcase(os.path.abspath(target)):
            continue
        step("Removing the old copy…")
        try:
            _remove_path(old.path)
        except OSError:
            pass   # in use or locked; harmless to leave behind
    return target


def _swap_in(new_file, target):
    backup = target + ".previous"
    if os.path.exists(backup):
        os.remove(backup)
    had_old = os.path.exists(target)
    try:
        if had_old:
            os.replace(target, backup)
        os.replace(new_file, target)
    except OSError as exc:
        if had_old and os.path.exists(backup) and not os.path.exists(target):
            os.replace(backup, target)
        raise InstallError(f"The app could not be put in place: {exc.strerror or exc}")
    if had_old:
        try:
            os.remove(backup)
        except OSError:
            pass


def _install_mac_bundle(zip_path, install_dir, target):
    # Unpack next to the destination so the final move is an instant rename
    # on the same disk, not a slow copy that can fail halfway.
    stage = tempfile.mkdtemp(prefix=".mrsi_install_", dir=install_dir)
    try:
        result = subprocess.run(["ditto", "-x", "-k", zip_path, stage],
                                capture_output=True, text=True)
        if result.returncode != 0:
            raise InstallError("The download could not be unpacked. Try again.")
        bundle = os.path.join(stage, MAC_BUNDLE)
        if not os.path.isdir(bundle):
            found = [os.path.join(root, d) for root, dirs, _ in os.walk(stage)
                     for d in dirs if d.endswith(".app") and "__MACOSX" not in root]
            if not found:
                raise InstallError("The download did not contain the application.")
            bundle = found[0]
        # Downloads made by a browser carry a quarantine flag; ours do not,
        # but a zip might have been fetched some other way.
        subprocess.run(["xattr", "-dr", "com.apple.quarantine", bundle], capture_output=True)

        backup = os.path.join(install_dir, f".{MAC_BUNDLE}.previous")
        if os.path.exists(backup):
            shutil.rmtree(backup, ignore_errors=True)
        had_old = os.path.exists(target)
        try:
            if had_old:
                os.rename(target, backup)
            os.rename(bundle, target)
        except OSError as exc:
            if had_old and os.path.exists(backup) and not os.path.exists(target):
                os.rename(backup, target)
            raise InstallError(f"The app could not be put in place: {exc.strerror or exc}")
        if had_old:
            shutil.rmtree(backup, ignore_errors=True)
        # LaunchServices caches app metadata; nudge it so Finder and Spotlight
        # show the new version straight away.
        subprocess.run(["touch", target], capture_output=True)
    finally:
        shutil.rmtree(stage, ignore_errors=True)
        try:
            os.remove(zip_path)
        except OSError:
            pass


def _remove_path(path):
    if os.path.isdir(path) and not path.endswith(".app"):
        # A legacy folder install: remove only what we put there.
        exe = os.path.join(path, WINDOWS_EXE)
        if os.path.exists(exe):
            os.remove(exe)
        if not os.listdir(path):
            os.rmdir(path)
    elif os.path.isdir(path):
        shutil.rmtree(path)
    else:
        os.remove(path)


# ====================================================================
# Windows integration
# ====================================================================

def _hidden():
    return {"creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0)}


def _create_shortcut(link_path, target):
    os.makedirs(os.path.dirname(link_path), exist_ok=True)
    # Paths go in through the environment, so no quoting can break them.
    script = ("$s = (New-Object -ComObject WScript.Shell).CreateShortcut($env:MRSI_LNK);"
              "$s.TargetPath = $env:MRSI_TARGET;"
              "$s.WorkingDirectory = Split-Path -Parent $env:MRSI_TARGET;"
              "$s.IconLocation = $env:MRSI_TARGET + ',0';"
              "$s.Description = 'Normalize IRMS data for the MRSI group';"
              "$s.Save()")
    env = dict(os.environ, MRSI_LNK=link_path, MRSI_TARGET=target)
    result = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
         "-Command", script], env=env, capture_output=True, text=True, timeout=60, **_hidden())
    if result.returncode != 0 or not os.path.exists(link_path):
        raise OSError(result.stderr.strip() or "shortcut was not created")


def _uninstall_command(install_dir, quiet=False):
    script = os.path.join(install_dir, UNINSTALL_SCRIPT)
    command = (f'powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden '
               f'-File "{script}"')
    return command + (" -Quiet" if quiet else "")


def register_uninstall(install_dir, version_text, size_kb):
    """Add (or refresh) the entry in Settings > Apps > Installed apps."""
    import winreg
    exe = app_path(install_dir)
    values = {
        "DisplayName": APP_NAME,
        "DisplayVersion": version_text,
        "Publisher": PUBLISHER,
        "DisplayIcon": exe,
        "InstallLocation": install_dir,
        "UninstallString": _uninstall_command(install_dir),
        "QuietUninstallString": _uninstall_command(install_dir, quiet=True),
        "URLInfoAbout": REPO_URL,
        "HelpLink": REPO_URL,
        "InstallDate": datetime.now().strftime("%Y%m%d"),
    }
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as key:
        for name, value in values.items():
            winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
        for name, value in (("NoModify", 1), ("NoRepair", 1), ("EstimatedSize", size_kb)):
            winreg.SetValueEx(key, name, 0, winreg.REG_DWORD, value)


def refresh_registered_version(version_text, exe_path):
    """Called by the app on start-up: after a self-update, keep the version
    shown in Settings > Apps in step with the version actually installed."""
    if sys.platform != "win32":
        return
    try:
        import winreg
        values = _registry_values()
        if (values and values.get("DisplayVersion") != version_text
                and os.path.normcase(values.get("DisplayIcon", "")) == os.path.normcase(exe_path)):
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY, 0,
                                winreg.KEY_SET_VALUE) as key:
                winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, version_text)
    except OSError:
        pass


# Run by Settings > Apps > Uninstall. Mirrors uninstall() below: remove only
# what the installer created, and never a folder that still has other files.
_UNINSTALL_PS1 = r"""param([switch]$Quiet)
$ErrorActionPreference = 'SilentlyContinue'
$AppName = '__APP_NAME__'
$Dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$Exe = Join-Path $Dir "$AppName.exe"
Set-Location $env:TEMP
Add-Type -AssemblyName System.Windows.Forms

function Ask($text, $buttons) {
    [System.Windows.Forms.MessageBox]::Show($text, "Uninstall $AppName", $buttons, 'Question')
}

if (-not $Quiet) {
    if ((Ask "Remove $AppName from this PC?`n`nYour workbooks and data files are not touched." 'YesNo') -ne 'Yes') { exit 1 }
}

$open = Get-Process | Where-Object { $_.Path -eq $Exe }
if ($open) {
    if (-not $Quiet) {
        if ((Ask "$AppName is open. Close it and continue?" 'OKCancel') -ne 'OK') { exit 1 }
    }
    $open | Stop-Process -Force
    Start-Sleep -Seconds 1
}

foreach ($folder in @([Environment]::GetFolderPath('Programs'), [Environment]::GetFolderPath('Desktop'))) {
    Remove-Item -LiteralPath (Join-Path $folder "$AppName.lnk") -Force
}
Remove-Item -LiteralPath 'HKCU:\__UNINSTALL_KEY__' -Recurse -Force
Remove-Item -LiteralPath $Exe -Force
Remove-Item -LiteralPath "$Exe.previous" -Force
Remove-Item -LiteralPath $MyInvocation.MyCommand.Path -Force
if (-not (Get-ChildItem -LiteralPath $Dir -Force)) { Remove-Item -LiteralPath $Dir -Force }

if (Test-Path -LiteralPath $Exe) {
    if (-not $Quiet) {
        [System.Windows.Forms.MessageBox]::Show("Some files could not be removed from:`n$Dir", "Uninstall $AppName", 'OK', 'Warning') | Out-Null
    }
    exit 2
}
if (-not $Quiet) {
    [System.Windows.Forms.MessageBox]::Show("$AppName has been removed.", "Uninstall $AppName", 'OK', 'Information') | Out-Null
}
exit 0
"""


def _write_uninstall_script(install_dir):
    text = (_UNINSTALL_PS1.replace("__APP_NAME__", APP_NAME)
            .replace("__UNINSTALL_KEY__", UNINSTALL_KEY))
    # UTF-8 with BOM: Windows PowerShell 5 reads BOM-less files as ANSI.
    with open(os.path.join(install_dir, UNINSTALL_SCRIPT), "w", encoding="utf-8-sig",
              newline="\r\n") as f:
        f.write(text)


# ====================================================================
# Uninstall and launch
# ====================================================================

def uninstall(installation):
    """Remove an installed copy and everything the installer added for it."""
    path = installation.path
    if os.path.exists(path) and is_running(path):
        raise InstallError("The tool is open. Close it, then try again.")
    try:
        if sys.platform == "win32":
            folder = installation.folder
            for link in (os.path.join(start_menu_dir(), SHORTCUT_NAME),
                         os.path.join(desktop_dir(), SHORTCUT_NAME)):
                if os.path.exists(link):
                    os.remove(link)
            values = _registry_values()
            if os.path.normcase(values.get("InstallLocation", "")) == os.path.normcase(folder):
                import winreg
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
            for name in (os.path.basename(path), os.path.basename(path) + ".previous",
                         UNINSTALL_SCRIPT):
                candidate = os.path.join(folder, name)
                if os.path.exists(candidate):
                    os.remove(candidate)
            if (not installation.legacy and os.path.isdir(folder)
                    and not os.listdir(folder)):
                os.rmdir(folder)
        elif os.path.exists(path):
            shutil.rmtree(path)
    except OSError as exc:
        raise InstallError(f"Some files could not be removed: {exc.strerror or exc}")


def _clean_env():
    """This installer's environment minus PyInstaller's own variables, which
    would confuse the app (itself a PyInstaller build) if it inherited them."""
    return {k: v for k, v in os.environ.items()
            if not (k.startswith("_PYI") or k.startswith("_MEI"))}


def launch(path):
    if sys.platform == "win32":
        subprocess.Popen([path], cwd=os.path.dirname(path), env=_clean_env(),
                         creationflags=subprocess.DETACHED_PROCESS
                         | subprocess.CREATE_NEW_PROCESS_GROUP, close_fds=True)
    else:
        subprocess.Popen(["open", path], env=_clean_env())


def reveal(path):
    """Show `path` selected in Explorer / Finder."""
    if sys.platform == "win32":
        subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
    else:
        subprocess.Popen(["open", "-R", path])


def format_size(n):
    if n >= 1024 ** 3:
        return f"{n / 1024 ** 3:.1f} GB"
    if n >= 1024 ** 2:
        return f"{n / 1024 ** 2:.1f} MB"
    return f"{n / 1024:.0f} KB"
