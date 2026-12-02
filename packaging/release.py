"""Release helpers used by .github/workflows/release.yml.

Each subcommand is one small step of a release, kept here (rather than as
shell inside the workflow) so it behaves the same on Windows and macOS
runners and can be tried locally:

    python packaging/release.py next patch       # print the next version, e.g. 2.1.2
    python packaging/release.py set 2.1.2        # write it into src/version.py
    python packaging/release.py smoke            # launch the built app, check it starts
    python packaging/release.py smoke --source   # same check, straight from src/
    python packaging/release.py smoke --installer [--source]   # same, for Setup
    python packaging/release.py installer-test   # really install + uninstall the latest release
    python packaging/release.py package app      # dist/ -> dist/release/ with release names
    python packaging/release.py package installer
    python packaging/release.py notes            # release notes from $RELEASE_NOTES
    python packaging/release.py installer-notes  # the text of the Installer release page

Build first (`python packaging/build.py app|installer`), then `smoke` and `package`.
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DIST = PROJECT_ROOT / "dist"
RELEASE_DIR = DIST / "release"
VERSION_FILE = PROJECT_ROOT / "src" / "version.py"

APP_NAME = "MRSI Data Normalization Tool"
INSTALLER_NAME = "MRSI_DNT_Installer"

# The names the updater and installer look for. Changing these breaks
# updating for everyone already installed, so leave them alone.
APP_ASSET = {"win32": "MRSI.Data.Normalization.Tool.exe",
             "darwin": "MRSI.Data.Normalization.Tool.app.zip"}
INSTALLER_ASSET = {"win32": "MRSI_DNT_Installer.exe",
                   "darwin": "MRSI_DNT_Installer.app.zip"}

VERSION_RE = re.compile(r"^v(\d+)\.(\d+)\.(\d+)$")


def latest_tag_version():
    """Highest vX.Y.Z tag in the repository, as a tuple (0, 0, 0 if none)."""
    tags = subprocess.run(["git", "tag", "--list", "v*"], cwd=PROJECT_ROOT,
                          capture_output=True, text=True, check=True).stdout.split()
    versions = [tuple(map(int, m.groups())) for t in tags if (m := VERSION_RE.match(t))]
    return max(versions, default=(0, 0, 0))


def cmd_next(args):
    major, minor, patch = latest_tag_version()
    if args.bump == "major":
        major, minor, patch = major + 1, 0, 0
    elif args.bump == "minor":
        minor, patch = minor + 1, 0
    else:
        patch += 1
    print(f"{major}.{minor}.{patch}")


def cmd_set(args):
    if not re.fullmatch(r"\d+\.\d+\.\d+", args.version):
        sys.exit(f"Not a version: {args.version!r} (expected e.g. 2.1.2)")
    text = VERSION_FILE.read_text(encoding="utf-8")
    new_text, count = re.subn(r'^__version__ = "[^"]*"$', f'__version__ = "{args.version}"',
                              text, flags=re.MULTILINE)
    if count != 1:
        sys.exit(f"Could not find the __version__ line in {VERSION_FILE}")
    VERSION_FILE.write_text(new_text, encoding="utf-8")
    print(f"src/version.py -> {args.version}")


def _built_executable(name):
    if sys.platform == "win32":
        return DIST / f"{name}.exe"
    return DIST / f"{name}.app" / "Contents" / "MacOS" / name


def cmd_smoke(args):
    """Start the app in smoke-test mode: it opens the main window and quits on
    its own. A non-zero exit or a hang fails the check. Qt draws offscreen, so
    the result does not depend on the build machine having a display."""
    what = "Setup" if args.installer else "the app"
    if args.source:
        entry = (PROJECT_ROOT / "src" / "utils" / "installer" / "installer.py" if args.installer
                 else PROJECT_ROOT / "src" / "main.py")
        command = [sys.executable, str(entry)]
    else:
        exe = _built_executable(INSTALLER_NAME if args.installer else APP_NAME)
        if not exe.exists():
            sys.exit(f"Built app not found: {exe}")
        command = [str(exe)]
    env = dict(os.environ, MRSI_SMOKE_TEST="1", QT_QPA_PLATFORM="offscreen")
    try:
        result = subprocess.run(command, env=env, timeout=args.timeout)
    except subprocess.TimeoutExpired:
        sys.exit(f"Smoke test failed: {what} did not finish starting within {args.timeout}s")
    if result.returncode != 0:
        sys.exit(f"Smoke test failed: {what} exited with code {result.returncode}")
    print(f"Smoke test passed: {what} starts and opens its main window.")


def cmd_installer_test(args):
    """Install the latest published release exactly as Setup would, check
    it landed with the right version (and, on Windows, its shortcuts and
    Settings > Apps entry), then uninstall it - first through Setup, then
    through the uninstall.ps1 that Settings > Apps runs - and check nothing
    is left behind. Meant for CI runners: on Windows it really writes to the
    current user's Start menu, Desktop and registry."""
    import tempfile
    sys.path.insert(0, str(PROJECT_ROOT / "src"))
    from utils.installer import core

    def check(condition, message):
        if not condition:
            sys.exit(f"Installer test failed: {message}")
        print(f"  ok  {message}")

    releases = core.fetch_releases()
    latest = releases[0]
    print(f"Latest release: {latest.tag} ({core.format_size(latest.size)})")
    root = Path(args.folder or tempfile.mkdtemp(prefix="mrsi_installer_test_"))
    folder = core.normalize_install_dir(str(root))
    download_dir = folder if sys.platform == "win32" else tempfile.gettempdir()

    def install_once():
        downloaded = core.download(latest, download_dir)
        check(os.path.exists(downloaded), "download verified against the published checksum")
        path = core.install(latest, downloaded, folder, step=print)
        check(os.path.exists(path), f"app installed at {path}")
        check(not os.path.exists(downloaded), "download cleaned up")
        found = core.installed_version(path)
        if sys.platform == "darwin" or found is not None:
            check(found == latest.version, f"installed version reads as {found}")
        else:
            print("  --  this release predates the version resource; skipped version read")
        return path

    def shortcuts():
        return [os.path.join(core.start_menu_dir(), core.SHORTCUT_NAME),
                os.path.join(core.desktop_dir(), core.SHORTCUT_NAME)]

    path = install_once()
    if sys.platform == "win32":
        check(all(os.path.exists(s) for s in shortcuts()), "Start menu and Desktop shortcuts exist")
        values = core._registry_values()
        check(values.get("DisplayVersion") == latest.version_text, "registered in Settings > Apps")
        check(os.path.exists(os.path.join(folder, core.UNINSTALL_SCRIPT)), "uninstall.ps1 written")
    found = core.find_installation()
    if sys.platform == "win32":
        check(found and os.path.normcase(found.path) == os.path.normcase(path),
              "Setup finds the install again")

    # Installing over an existing copy must swap cleanly.
    path = install_once()

    core.uninstall(core.Installation(path, latest.version))
    check(not os.path.exists(path), "Setup's uninstall removed the app")
    if sys.platform == "win32":
        check(not any(os.path.exists(s) for s in shortcuts()), "shortcuts removed")
        check(not core._registry_values(), "Settings > Apps entry removed")
        check(not os.path.exists(folder), "install folder removed")

        path = install_once()
        quiet = core._registry_values()["QuietUninstallString"]
        result = subprocess.run(quiet, shell=True, timeout=120)
        check(result.returncode == 0, f"uninstall.ps1 exited cleanly ({result.returncode})")
        check(not os.path.exists(path), "uninstall.ps1 removed the app")
        check(not any(os.path.exists(s) for s in shortcuts()), "uninstall.ps1 removed the shortcuts")
        check(not core._registry_values(), "uninstall.ps1 removed the Settings > Apps entry")
        check(not os.path.exists(folder), "uninstall.ps1 removed the install folder")
    print("Installer test passed.")


def _mac_min_os(bundle):
    """The newest 'minos' any binary in `bundle` was built for, e.g. (14, 4)."""
    highest = (0, 0)
    for path in bundle.rglob("*"):
        if path.is_symlink() or not path.is_file():
            continue
        if not (path.suffix in (".so", ".dylib") or os.access(path, os.X_OK)):
            continue
        out = subprocess.run(["vtool", "-show-build", str(path)], capture_output=True,
                             text=True).stdout
        for line in out.splitlines():
            parts = line.split()
            if len(parts) == 2 and parts[0] == "minos":
                version = tuple(int(p) for p in parts[1].split(".")[:2])
                highest = max(highest, version)
    return highest


def _check_mac_minimum(bundle):
    """Fail the release if a dependency bump made the app need a newer
    macOS than Setup's requirement check allows for."""
    sys.path.insert(0, str(PROJECT_ROOT / "src"))
    from utils.installer.system_check import MIN_MACOS
    needed = _mac_min_os(bundle)
    if needed > tuple(MIN_MACOS):
        sys.exit(f"{bundle.name} needs macOS {needed[0]}.{needed[1]}, but Setup only requires "
                 f"{MIN_MACOS[0]}.{MIN_MACOS[1]}. Raise MIN_MACOS in "
                 "src/utils/installer/system_check.py (or pin the dependency that moved).")
    print(f"{bundle.name}: needs macOS {needed[0]}.{needed[1]} (Setup requires "
          f"{MIN_MACOS[0]}.{MIN_MACOS[1]}) - ok")


def _zip_app(app_path, zip_path):
    # ditto, as Finder's "Compress" does: it keeps the symlinks inside the
    # Qt frameworks, which `zip -r` would turn into copies and break.
    subprocess.run(["ditto", "-c", "-k", "--sequesterRsrc", "--keepParent",
                    str(app_path), str(zip_path)], check=True)


def cmd_package(args):
    """Copy (Windows) or zip (macOS) the builds into dist/release/ under the
    names the updater and Setup look for."""
    if RELEASE_DIR.exists():
        shutil.rmtree(RELEASE_DIR)
    RELEASE_DIR.mkdir(parents=True)
    platform = "win32" if sys.platform == "win32" else "darwin"
    names = {"app": [APP_NAME], "installer": [INSTALLER_NAME],
             "all": [APP_NAME, INSTALLER_NAME]}[args.target]
    assets = {APP_NAME: APP_ASSET[platform], INSTALLER_NAME: INSTALLER_ASSET[platform]}

    for name in names:
        if platform == "win32":
            shutil.copy2(DIST / f"{name}.exe", RELEASE_DIR / assets[name])
        else:
            _check_mac_minimum(DIST / f"{name}.app")
            _zip_app(DIST / f"{name}.app", RELEASE_DIR / assets[name])

    for item in sorted(RELEASE_DIR.iterdir()):
        print(f"{item.name}  ({item.stat().st_size / 1_048_576:.1f} MB)")


def cmd_notes(args):
    """Turn the one-line notes typed into the workflow form into a bullet
    list: items are separated with semicolons."""
    raw = os.environ.get("RELEASE_NOTES", "")
    items = [part.strip(" -\t") for part in raw.split(";") if part.strip(" -\t")]
    lines = [f"- {item}" for item in items] or ["- Bug fixes and improvements"]
    print("\n".join(lines))


def cmd_installer_notes(args):
    """The page text of the Installer release, written each time Setup is
    published so it never drifts from what Setup actually does."""
    sys.path.insert(0, str(PROJECT_ROOT / "src"))
    from utils.installer.system_check import MIN_MACOS
    print(f"""### MRSI Data Normalization Tool - Setup

Download Setup for your computer, open it, and follow the steps. It always installs the newest version.

| Your computer | Download |
|---|---|
| Windows 10 (1809+) or 11, 64-bit | **{INSTALLER_ASSET['win32']}** |
| Mac with Apple Silicon (M1 or newer), macOS {MIN_MACOS[0]}.{MIN_MACOS[1]}+ | **{INSTALLER_ASSET['darwin']}** (double-click to unzip, then open) |

**What Setup does**
- Checks that this computer can run the tool (system version, processor, memory, disk space, Microsoft Excel).
- Downloads the version you pick (the newest is preselected; older versions stay available) and verifies it against the published checksum.
- **Windows:** installs for your account only, so no administrator password is needed, and adds a Start menu entry, an optional Desktop shortcut, and an entry in **Settings > Apps** for uninstalling.
- **Mac:** installs into Applications.
- Finds an existing install and offers to update it, reinstall it, or remove it. Copies left on the Desktop by the old installer can be cleaned up.

After that the tool keeps itself up to date: each time it starts it offers new versions.

**First launch:** Setup and the tool are not code-signed. On Windows, if SmartScreen says *"Windows protected your PC"*, choose **More info > Run anyway**. On a Mac, if Setup *can't be opened*, right-click it and choose **Open**.
""")


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("next", help="print the next version number")
    p.add_argument("bump", choices=["patch", "minor", "major"])
    p.set_defaults(func=cmd_next)

    p = sub.add_parser("set", help="write a version into src/version.py")
    p.add_argument("version")
    p.set_defaults(func=cmd_set)

    p = sub.add_parser("smoke", help="check the app starts")
    p.add_argument("--source", action="store_true", help="run from src/ instead of the build")
    p.add_argument("--installer", action="store_true", help="check Setup instead of the app")
    p.add_argument("--timeout", type=int, default=180)
    p.set_defaults(func=cmd_smoke)

    p = sub.add_parser("package", help="copy/zip the build into dist/release")
    p.add_argument("target", choices=["app", "installer", "all"])
    p.set_defaults(func=cmd_package)

    p = sub.add_parser("notes", help="format release notes from $RELEASE_NOTES")
    p.set_defaults(func=cmd_notes)

    p = sub.add_parser("installer-notes", help="print the Installer release page text")
    p.set_defaults(func=cmd_installer_notes)

    p = sub.add_parser("installer-test", help="install and uninstall the latest release")
    p.add_argument("--folder", help="where to install (default: a new temporary folder)")
    p.set_defaults(func=cmd_installer_test)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
