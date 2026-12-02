"""Entry point for MRSI DNT Setup, the standalone installer.

Built and shipped separately from the app; see packaging/installer.spec and
the Release workflow. The work lives next to this file:

    system_check.py   can this computer run the tool?
    core.py           releases, download, install, uninstall (no Qt)
    ui.py             the wizard window

Set MRSI_SMOKE_TEST=1 to open the window and quit at once without touching
the network; the release workflow uses it to check a built installer starts.
"""

import os
import sys

# Running this file directly puts its own folder on sys.path, not src/,
# so make the shared packages importable either way.
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))

from PyQt6.QtWidgets import QApplication  # noqa: E402

from utils.installer.ui import InstallerWindow  # noqa: E402
from utils.resources import app_icon  # noqa: E402

APP_USER_MODEL_ID = "mrsi.dnt.installer"


def main():
    if sys.platform == "win32":
        # Groups the taskbar button under our icon rather than Python's.
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_USER_MODEL_ID)
        except Exception:
            pass

    app = QApplication(sys.argv)
    app.setApplicationName("MRSI DNT Setup")
    app.setWindowIcon(app_icon())

    window = InstallerWindow(smoke_test=bool(os.environ.get("MRSI_SMOKE_TEST")))
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
