"""The installer window: a four-step wizard styled like the DNT itself.

    Welcome   system check, and what is already installed
    Options   version, location, shortcuts
    Install   download, verify, put in place
    Finish    launch, or what went wrong

All slow work (network, disk, subprocesses) runs in core.py on a Task
thread; this module only arranges widgets and reacts to results.
"""

import os
import sys
import tempfile
import time

from PyQt6.QtCore import Qt, QThread, QTimer, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices, QFont, QPalette
from PyQt6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QFileDialog, QFrame, QGridLayout,
    QHBoxLayout, QLabel, QLineEdit, QMessageBox, QProgressBar, QPushButton,
    QSizePolicy, QStackedWidget, QTextBrowser, QVBoxLayout, QWidget,
)

from utils.installer import core, system_check
from utils.installer.system_check import FAIL, PASS, WARN
from utils.resources import app_icon, logo_pixmap

IS_MAC = sys.platform == "darwin"
FILE_MANAGER = "Finder" if IS_MAC else "File Explorer"

# The DNT's own palette (gui/main_window.py), plus McMaster maroon for accents.
LIGHT = {
    "bg": "#FAFAFA", "text": "#202124", "muted": "#5F6368", "faint": "#80868B",
    "sidebar": "#F1F1F3", "border": "#DADCE0", "card": "#F7F7F7", "input": "#FFFFFF",
    "accent": "#7A003C", "primary": "#4CAF50", "primary_hover": "#45A049",
    "secondary": "#9E9E9E", "secondary_hover": "#757575",
    "disabled_bg": "#C9CCCF", "disabled_text": "#F4F5F6",
    "pass": "#2E7D32", "warn": "#E8A317", "fail": "#D32F2F", "pending": "#BDC1C6",
    "notice_bg": "#FFF8E1", "notice_border": "#F3D27A", "notes_bg": "#FFFFFF",
}
DARK = {
    "bg": "#1E1F22", "text": "#E8EAED", "muted": "#B0B3B8", "faint": "#8A8D91",
    "sidebar": "#2A2B2E", "border": "#3A3B3E", "card": "#2A2B2E", "input": "#151618",
    "accent": "#FF6B8B", "primary": "#2E7D32", "primary_hover": "#376B2E",
    "secondary": "#424242", "secondary_hover": "#616161",
    "disabled_bg": "#3A3B3E", "disabled_text": "#7E8185",
    "pass": "#4CAF50", "warn": "#F2B53A", "fail": "#EF5350", "pending": "#5F6368",
    "notice_bg": "#3A3220", "notice_border": "#6B5A2A", "notes_bg": "#151618",
}


def stylesheet(c):
    return f"""
    QWidget {{ background-color: {c['bg']}; color: {c['text']}; font-family: Arial; font-size: 13px; }}
    QLabel, QCheckBox {{ background: transparent; }}
    QFrame#sidebar {{ background-color: {c['sidebar']}; border-right: 1px solid {c['border']}; }}
    QFrame#sidebar QLabel {{ background: transparent; }}
    QFrame#logoCard {{ background-color: #FFFFFF; border-radius: 10px; }}
    QFrame#footer {{ border-top: 1px solid {c['border']}; }}
    QFrame#card {{ background-color: {c['card']}; border: 1px solid {c['border']}; border-radius: 8px; }}
    QFrame#card QLabel {{ background: transparent; }}
    QFrame#notice {{ background-color: {c['notice_bg']}; border: 1px solid {c['notice_border']}; border-radius: 6px; }}
    QFrame#notice QLabel {{ background: transparent; }}
    QLabel#pageTitle {{ font-size: 20px; font-weight: bold; }}
    QLabel#pageIntro {{ color: {c['muted']}; }}
    QLabel#section {{ font-weight: bold; }}
    QLabel#muted {{ color: {c['muted']}; }}
    QLabel#faint {{ color: {c['faint']}; font-size: 11px; }}
    QLabel#stepCurrent {{ color: {c['accent']}; font-weight: bold; }}
    QLabel#stepDone {{ color: {c['text']}; }}
    QLabel#stepTodo {{ color: {c['faint']}; }}

    QPushButton {{ background-color: {c['primary']}; color: white; border: none; border-radius: 6px;
                   padding: 8px 18px; font-size: 13px; min-width: 64px; }}
    QPushButton:hover {{ background-color: {c['primary_hover']}; }}
    QPushButton:disabled {{ background-color: {c['disabled_bg']}; color: {c['disabled_text']}; }}
    QPushButton#secondary {{ background-color: {c['secondary']}; }}
    QPushButton#secondary:hover {{ background-color: {c['secondary_hover']}; }}
    QPushButton#danger {{ background-color: {c['fail']}; }}
    QPushButton#link {{ background: transparent; color: {c['accent']}; padding: 0; min-width: 0;
                        text-align: left; }}
    QPushButton#link:hover {{ text-decoration: underline; }}
    QPushButton#link:disabled {{ color: {c['faint']}; background: transparent; }}

    QComboBox, QLineEdit {{ background-color: {c['input']}; border: 1px solid {c['border']};
                            border-radius: 5px; padding: 6px 8px; }}
    QComboBox:focus, QLineEdit:focus {{ border: 1px solid {c['accent']}; }}
    QComboBox:disabled, QLineEdit:disabled {{ color: {c['faint']}; }}
    QComboBox QAbstractItemView {{ background-color: {c['input']}; border: 1px solid {c['border']};
                                   selection-background-color: {c['accent']}; selection-color: white; }}
    QTextBrowser {{ background-color: {c['notes_bg']}; border: 1px solid {c['border']};
                    border-radius: 6px; padding: 6px; }}
    QProgressBar {{ background-color: {c['card']}; border: 1px solid {c['border']}; border-radius: 6px;
                    height: 14px; text-align: center; font-size: 11px; }}
    QProgressBar::chunk {{ background-color: {c['primary']}; border-radius: 5px; }}
    """


def _flatten_headings(markdown):
    """Release notes use big '#' headings that swamp a small box; show
    them as bold lines instead."""
    lines = []
    for line in (markdown or "").splitlines():
        stripped = line.lstrip()
        if stripped.startswith("#"):
            text = stripped.lstrip("#").strip()
            line = f"**{text}**" if text else ""
        lines.append(line)
    return "\n".join(lines).strip()


def is_dark_mode():
    app = QApplication.instance()
    return bool(app) and app.palette().color(QPalette.ColorRole.Window).lightness() < 128


# =====================================================================
# Background work
# =====================================================================

class Task(QThread):
    """Runs `fn(task)` off the GUI thread. `fn` may call task.report(...)
    and should poll task.cancelled()."""

    reported = pyqtSignal(object)
    succeeded = pyqtSignal(object)
    failed = pyqtSignal(str)
    was_cancelled = pyqtSignal()

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self._fn = fn
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def cancelled(self):
        return self._cancel

    def report(self, value):
        self.reported.emit(value)

    def run(self):
        try:
            result = self._fn(self)
        except core.Cancelled:
            self.was_cancelled.emit()
        except core.InstallError as exc:
            self.failed.emit(str(exc))
        except Exception as exc:  # noqa: BLE001 - shown to the user
            self.failed.emit(f"Something unexpected went wrong: {type(exc).__name__}: {exc}")
        else:
            self.succeeded.emit(result)


# =====================================================================
# Small widgets
# =====================================================================

class StatusIcon(QLabel):
    """A round badge: ✓ pass, ! warn, ✕ fail, … checking, ○ waiting."""

    GLYPHS = {PASS: "✓", WARN: "!", FAIL: "✕", "busy": "…", "todo": ""}

    def __init__(self, colors, state="todo"):
        super().__init__()
        self.colors = colors
        self.setFixedSize(20, 20)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.set_state(state)

    def set_state(self, state):
        c = self.colors
        fill = {PASS: c["pass"], WARN: c["warn"], FAIL: c["fail"]}.get(state)
        if fill:
            style = f"background-color: {fill}; color: white; border-radius: 10px; font-weight: bold; font-size: 12px;"
        elif state == "busy":
            style = f"border: 2px solid {c['accent']}; color: {c['accent']}; border-radius: 10px; font-size: 10px; font-weight: bold;"
        else:
            style = f"border: 2px solid {c['pending']}; border-radius: 10px;"
        self.setStyleSheet(style)
        self.setText(self.GLYPHS.get(state, ""))


class CheckRow(QWidget):
    """One requirement: badge, name, and what was found."""

    def __init__(self, colors, name):
        super().__init__()
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, False)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 3, 0, 3)
        layout.setSpacing(10)
        self.icon = StatusIcon(colors, "busy")
        layout.addWidget(self.icon, 0, Qt.AlignmentFlag.AlignTop)
        self.name = QLabel(name)
        self.name.setFixedWidth(120)
        self.name.setStyleSheet("font-weight: bold;")
        layout.addWidget(self.name, 0, Qt.AlignmentFlag.AlignTop)
        self.detail = QLabel("Checking…")
        self.detail.setObjectName("muted")
        self.detail.setWordWrap(True)
        layout.addWidget(self.detail, 1)

    def set_check(self, check):
        self.icon.set_state(check.status)
        self.detail.setText(check.detail)


def heading(title, intro=None):
    box = QVBoxLayout()
    box.setSpacing(4)
    t = QLabel(title)
    t.setObjectName("pageTitle")
    box.addWidget(t)
    if intro:
        i = QLabel(intro)
        i.setObjectName("pageIntro")
        i.setWordWrap(True)
        box.addWidget(i)
    return box


def card(object_name="card"):
    frame = QFrame()
    frame.setObjectName(object_name)
    layout = QVBoxLayout(frame)
    layout.setContentsMargins(14, 12, 14, 12)
    layout.setSpacing(6)
    return frame, layout


# =====================================================================
# The window
# =====================================================================

STEPS = ["Welcome", "Options", "Install", "Finish"]


class InstallerWindow(QWidget):

    def __init__(self, smoke_test=False):
        super().__init__()
        self.smoke_test = smoke_test
        self.colors = DARK if is_dark_mode() else LIGHT
        self.releases = []
        self.installation = None          # the current standard install, if any
        self.legacy = []                  # copies on the Desktop from the old installer
        self.checks = []
        self.network_ok = False
        self.task = None
        self.installed_path = None
        self.busy = False

        self.setWindowTitle(f"{core.APP_NAME} Setup")
        self.setWindowIcon(app_icon())
        self.setStyleSheet(stylesheet(self.colors))
        self.setFixedSize(760, 560)

        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._build_sidebar())

        right = QVBoxLayout()
        right.setContentsMargins(0, 0, 0, 0)
        right.setSpacing(0)
        self.pages = QStackedWidget()
        self.pages.addWidget(self._build_welcome())
        self.pages.addWidget(self._build_options())
        self.pages.addWidget(self._build_progress())
        self.pages.addWidget(self._build_finish())
        right.addWidget(self.pages, 1)
        right.addWidget(self._build_footer())
        root.addLayout(right, 1)

        self.path_timer = QTimer(self, singleShot=True, interval=300)
        self.path_timer.timeout.connect(self.validate_location)

        self.go_to(0)
        if smoke_test:
            QTimer.singleShot(1500, self._finish_smoke_test)
        else:
            QTimer.singleShot(0, self.start_checks)

    # ------------------------------------------------------------ layout

    def _build_sidebar(self):
        bar = QFrame()
        bar.setObjectName("sidebar")
        bar.setFixedWidth(210)
        layout = QVBoxLayout(bar)
        layout.setContentsMargins(20, 24, 20, 18)

        logo_card = QFrame()
        logo_card.setObjectName("logoCard")
        logo_layout = QVBoxLayout(logo_card)
        logo_layout.setContentsMargins(6, 6, 6, 6)
        logo = QLabel()
        pixmap = logo_pixmap(150)
        if pixmap.isNull():
            logo.setText("MRSI")
            logo.setStyleSheet("color: #7A003C; font-size: 28px; font-weight: bold;")
        else:
            logo.setPixmap(pixmap)
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo.setCursor(Qt.CursorShape.PointingHandCursor)
        logo.setToolTip("Open the project page")
        logo.mousePressEvent = lambda e: QDesktopServices.openUrl(QUrl(core.REPO_URL))
        logo_layout.addWidget(logo)
        layout.addWidget(logo_card)
        layout.addSpacing(26)

        self.step_labels = []
        for number, name in enumerate(STEPS, 1):
            label = QLabel()
            label.setTextFormat(Qt.TextFormat.RichText)
            label.setProperty("step", (number, name))
            self.step_labels.append(label)
            layout.addWidget(label)
            layout.addSpacing(6)

        layout.addStretch()
        return bar

    def _build_footer(self):
        footer = QFrame()
        footer.setObjectName("footer")
        layout = QHBoxLayout(footer)
        layout.setContentsMargins(28, 12, 28, 14)
        self.footer_note = QLabel("")
        self.footer_note.setObjectName("faint")
        layout.addWidget(self.footer_note, 1)
        self.back_btn = QPushButton("Back")
        self.back_btn.setObjectName("secondary")
        self.back_btn.clicked.connect(self.on_back)
        self.cancel_btn = QPushButton("Cancel")
        self.cancel_btn.setObjectName("secondary")
        self.cancel_btn.clicked.connect(self.on_cancel)
        self.next_btn = QPushButton("Next")
        self.next_btn.setDefault(True)
        self.next_btn.clicked.connect(self.on_next)
        for button in (self.back_btn, self.cancel_btn, self.next_btn):
            button.setCursor(Qt.CursorShape.PointingHandCursor)
            layout.addWidget(button)
        return footer

    def _page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(32, 28, 32, 12)
        layout.setSpacing(14)
        return page, layout

    def _build_welcome(self):
        page, layout = self._page()
        layout.addLayout(heading(
            f"Welcome to {core.APP_NAME} Setup",
            "Setup checks that this computer can run the tool, then downloads the "
            "version you choose straight from the official releases."))

        frame, box = card()
        title = QLabel("System check")
        title.setObjectName("section")
        box.addWidget(title)
        self.check_rows = {}
        for name in ("Operating system", "Processor", "Memory", "Microsoft Excel",
                     "Internet connection"):
            row = CheckRow(self.colors, name)
            self.check_rows[name] = row
            box.addWidget(row)
        retry_row = QHBoxLayout()
        retry_row.addStretch()
        self.retry_btn = QPushButton("Check again")
        self.retry_btn.setObjectName("link")
        self.retry_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.retry_btn.clicked.connect(self.start_checks)
        self.retry_btn.hide()
        retry_row.addWidget(self.retry_btn)
        box.addLayout(retry_row)
        layout.addWidget(frame)

        self.existing_card, existing = card()
        self.existing_label = QLabel()
        self.existing_label.setWordWrap(True)
        self.existing_label.setTextFormat(Qt.TextFormat.RichText)
        existing.addWidget(self.existing_label)
        self.uninstall_btn = QPushButton(f"Uninstall {core.APP_NAME}…")
        self.uninstall_btn.setObjectName("link")
        self.uninstall_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.uninstall_btn.clicked.connect(self.on_uninstall)
        existing.addWidget(self.uninstall_btn, 0, Qt.AlignmentFlag.AlignLeft)
        self.existing_card.hide()
        layout.addWidget(self.existing_card)

        layout.addStretch()
        return page

    def _build_options(self):
        page, layout = self._page()
        layout.setSpacing(10)
        layout.addLayout(heading("Choose what to install"))

        version_label = QLabel("Version")
        version_label.setObjectName("section")
        layout.addWidget(version_label)
        self.version_combo = QComboBox()
        self.version_combo.currentIndexChanged.connect(self.on_version_changed)
        layout.addWidget(self.version_combo)

        self.version_notice, notice_box = card("notice")
        notice_box.setContentsMargins(10, 7, 10, 7)
        self.version_notice_label = QLabel()
        self.version_notice_label.setWordWrap(True)
        notice_box.addWidget(self.version_notice_label)
        self.version_notice.hide()
        layout.addWidget(self.version_notice)

        self.notes = QTextBrowser()
        self.notes.setOpenExternalLinks(True)
        self.notes.setFixedHeight(118)
        layout.addWidget(self.notes)

        location_label = QLabel("Install location")
        location_label.setObjectName("section")
        layout.addWidget(location_label)
        path_row = QHBoxLayout()
        self.path_input = QLineEdit(core.default_install_dir())
        self.path_input.textChanged.connect(lambda: self.path_timer.start())
        path_row.addWidget(self.path_input, 1)
        self.browse_btn = QPushButton("Browse…")
        self.browse_btn.setObjectName("secondary")
        self.browse_btn.clicked.connect(self.on_browse)
        path_row.addWidget(self.browse_btn)
        layout.addLayout(path_row)

        location_status = QHBoxLayout()
        location_status.setSpacing(8)
        self.location_icon = StatusIcon(self.colors, "busy")
        self.location_icon.setFixedSize(16, 16)
        location_status.addWidget(self.location_icon, 0, Qt.AlignmentFlag.AlignTop)
        self.location_detail = QLabel("")
        self.location_detail.setObjectName("muted")
        self.location_detail.setWordWrap(True)
        location_status.addWidget(self.location_detail, 1)
        layout.addLayout(location_status)

        self.desktop_checkbox = QCheckBox("Create a desktop shortcut")
        self.desktop_checkbox.setChecked(True)
        self.desktop_checkbox.setVisible(not IS_MAC)
        layout.addWidget(self.desktop_checkbox)
        self.legacy_checkbox = QCheckBox()
        self.legacy_checkbox.setChecked(True)
        self.legacy_checkbox.hide()
        layout.addWidget(self.legacy_checkbox)

        layout.addStretch()
        return page

    def _build_progress(self):
        page, layout = self._page()
        self.progress_heading = QLabel("Installing")
        self.progress_heading.setObjectName("pageTitle")
        layout.addWidget(self.progress_heading)
        self.progress_intro = QLabel("This usually takes under a minute.")
        self.progress_intro.setObjectName("pageIntro")
        layout.addWidget(self.progress_intro)
        layout.addSpacing(6)

        frame, box = card()
        self.stage_rows = []
        for name in ("Download", "Verify", "Install", "Finish setup"):
            row = QHBoxLayout()
            row.setSpacing(10)
            icon = StatusIcon(self.colors, "todo")
            label = QLabel(name)
            row.addWidget(icon)
            row.addWidget(label, 1)
            box.addLayout(row)
            self.stage_rows.append((icon, label))
        layout.addWidget(frame)

        layout.addSpacing(8)
        self.progress_bar = QProgressBar()
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setFixedHeight(14)
        layout.addWidget(self.progress_bar)
        self.progress_detail = QLabel("")
        self.progress_detail.setObjectName("muted")
        layout.addWidget(self.progress_detail)
        layout.addStretch()
        return page

    def _build_finish(self):
        page, layout = self._page()
        layout.addSpacing(20)
        self.finish_icon = QLabel()
        self.finish_icon.setFixedSize(56, 56)
        self.finish_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.finish_icon)
        self.finish_title = QLabel()
        self.finish_title.setObjectName("pageTitle")
        layout.addWidget(self.finish_title)
        self.finish_text = QLabel()
        self.finish_text.setObjectName("pageIntro")
        self.finish_text.setWordWrap(True)
        self.finish_text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self.finish_text)

        self.launch_checkbox = QCheckBox(f"Open {core.APP_NAME} now")
        self.launch_checkbox.setChecked(True)
        layout.addWidget(self.launch_checkbox)
        self.reveal_btn = QPushButton(f"Show in {FILE_MANAGER}")
        self.reveal_btn.setObjectName("link")
        self.reveal_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.reveal_btn.clicked.connect(lambda: core.reveal(self.installed_path))
        layout.addWidget(self.reveal_btn, 0, Qt.AlignmentFlag.AlignLeft)

        self.finish_tips = QLabel()
        self.finish_tips.setObjectName("muted")
        self.finish_tips.setWordWrap(True)
        layout.addSpacing(8)
        layout.addWidget(self.finish_tips)
        layout.addStretch()
        return page

    # ------------------------------------------------------------ navigation

    def go_to(self, index):
        self.pages.setCurrentIndex(index)
        c = self.colors
        for i, label in enumerate(self.step_labels):
            number, name = label.property("step")
            if i == index:
                badge, color, weight = c["accent"], c["accent"], "bold"
                text_color = "white"
            elif i < index:
                badge, color, weight = c["pass"], c["text"], "normal"
                text_color = "white"
            else:
                badge, color, weight = "transparent", c["faint"], "normal"
                text_color = c["faint"]
            mark = "✓" if i < index else str(number)
            border = c["pending"] if i > index else badge
            label.setText(
                f"<table cellspacing='0' cellpadding='0'><tr>"
                f"<td><span style='background-color:{badge}; color:{text_color};"
                f" border:1px solid {border}; font-size:11px; font-weight:bold;'>"
                f"&nbsp;{mark}&nbsp;</span></td>"
                f"<td>&nbsp;&nbsp;<span style='color:{color}; font-weight:{weight};'>{name}</span></td>"
                f"</tr></table>")
        self.update_buttons()

    def update_buttons(self):
        page = self.pages.currentIndex()
        self.back_btn.setVisible(page == 1)
        self.cancel_btn.setVisible(page in (0, 1, 2))
        self.cancel_btn.setEnabled(True)
        self.next_btn.setVisible(page != 2)
        self.footer_note.setText("")

        if page == 0:
            self.next_btn.setText("Next")
            blocked = any(ch.blocks_install for ch in self.checks)
            ready = bool(self.releases) and self.network_ok and not blocked and not self.busy
            self.next_btn.setEnabled(ready)
            if blocked:
                self.footer_note.setText("This computer does not meet the requirements.")
        elif page == 1:
            self.next_btn.setText(self._action_word())
            self.next_btn.setEnabled(self.location_ok and self.selected_release() is not None)
        elif page == 3:
            self.next_btn.setText("Finish" if self.installed_path or self.finish_ok else "Close")
            self.next_btn.setEnabled(True)
            if not self.finish_ok and self.finish_can_retry:
                self.back_btn.setVisible(True)
                self.back_btn.setText("Try again")
            else:
                self.back_btn.setText("Back")

    location_ok = False
    finish_ok = False
    finish_can_retry = False

    def on_next(self):
        page = self.pages.currentIndex()
        if page == 0:
            self.go_to(1)
            self.validate_location()
        elif page == 1:
            self.start_install()
        elif page == 3:
            if self.installed_path and self.launch_checkbox.isVisible() and self.launch_checkbox.isChecked():
                try:
                    core.launch(self.installed_path)
                except OSError as exc:
                    QMessageBox.warning(self, "Could not open the tool",
                                        f"The tool is installed but could not be opened:\n{exc}")
            self.close()

    def on_back(self):
        page = self.pages.currentIndex()
        if page == 1:
            self.go_to(0)
        elif page == 3:
            self.back_btn.setText("Back")
            self.go_to(1)
            self.validate_location()

    def on_cancel(self):
        self.close()

    def closeEvent(self, event):
        if self.task and self.task.isRunning():
            if self.pages.currentIndex() == 2 and not self.cancel_btn.isEnabled():
                # Mid-swap: stopping now could leave neither version in place.
                event.ignore()
                return
            if self.pages.currentIndex() == 2 and not self.smoke_test:
                answer = QMessageBox.question(
                    self, "Cancel installation?",
                    "Stop installing? Nothing on your computer will be changed.",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    QMessageBox.StandardButton.No)
                if answer != QMessageBox.StandardButton.Yes:
                    event.ignore()
                    return
            self.task.cancel()
            if not self.task.wait(3000):
                # Still waiting on GitHub. Nothing is half-written at this
                # point, and Qt aborts if a running thread is destroyed, so
                # leave straight away.
                os._exit(0)
        event.accept()

    # ------------------------------------------------------------ welcome

    def start_checks(self):
        self.retry_btn.hide()
        self.network_ok = False
        self.busy = True
        for row in self.check_rows.values():
            row.icon.set_state("busy")
            row.detail.setText("Checking…")
        self.update_buttons()

        def work(task):
            checks = system_check.run_all()
            task.report(("checks", checks))
            installation = core.find_installation()
            legacy = core.find_legacy_copies()
            task.report(("installed", (installation, legacy)))
            started = time.monotonic()
            try:
                releases = core.fetch_releases()
                elapsed = time.monotonic() - started
                return ("ok", releases, elapsed)
            except core.InstallError as exc:
                return ("error", str(exc), 0)

        self.task = Task(work, self)
        self.task.reported.connect(self.on_check_report)
        self.task.succeeded.connect(self.on_checks_done)
        self.task.failed.connect(lambda msg: self.on_checks_done(("error", msg, 0)))
        self.task.start()

    def on_check_report(self, item):
        kind, value = item
        if kind == "checks":
            self.checks = value
            for check in value:
                if check.name in self.check_rows:
                    self.check_rows[check.name].set_check(check)
        elif kind == "installed":
            self.installation, self.legacy = value
            self.show_existing()
        self.update_buttons()

    def on_checks_done(self, result):
        self.busy = False
        status, value, _ = result
        row = self.check_rows["Internet connection"]
        if status == "ok":
            self.releases = value
            self.network_ok = True
            latest = value[0]
            row.set_check(system_check.Check(
                "Internet connection", PASS,
                f"Connected to GitHub. Latest version: v{latest.version_text}"))
            self.fill_versions()
        else:
            row.set_check(system_check.Check("Internet connection", FAIL, value))
            self.retry_btn.show()
        if any(ch.status == FAIL for ch in self.checks):
            self.retry_btn.show()
        self.show_existing()
        self.update_buttons()

    def show_existing(self):
        inst = self.installation
        if inst:
            latest = self.releases[0] if self.releases else None
            state = ""
            if latest and inst.version:
                if inst.version >= latest.version:
                    state = " It is up to date."
                else:
                    state = f" v{latest.version_text} is available."
            self.existing_label.setText(
                f"<b>Already installed:</b> {inst.version_text}<br>"
                f"<span style='color:{self.colors['muted']}'>{inst.path}</span><br>"
                f"<span style='color:{self.colors['muted']}'>You can update, reinstall a "
                f"different version, or remove it.{state}</span>")
            self.uninstall_btn.show()
            self.existing_card.show()
            self.path_input.setText(inst.folder)
        elif self.legacy:
            old = self.legacy[0]
            self.existing_label.setText(
                f"<b>Found an older copy on your Desktop</b> ({old.version_text})<br>"
                f"<span style='color:{self.colors['muted']}'>Setup will install the tool "
                f"properly{' with a Start menu entry' if not IS_MAC else ' in Applications'} "
                f"and can remove the Desktop copy for you.</span>")
            self.uninstall_btn.hide()
            self.existing_card.show()
        else:
            self.existing_card.hide()

        if self.legacy:
            names = ", ".join(os.path.basename(o.path) for o in self.legacy)
            self.legacy_checkbox.setText(f"Remove the old copy on the Desktop ({names})")
            self.legacy_checkbox.show()
        else:
            self.legacy_checkbox.hide()

    # ------------------------------------------------------------ options

    def fill_versions(self):
        self.version_combo.blockSignals(True)
        self.version_combo.clear()
        for i, release in enumerate(self.releases):
            parts = [f"v{release.version_text}"]
            if i == 0:
                parts[0] += "  (latest)"
            if self.installation and self.installation.version == release.version:
                parts[0] += "  (installed)"
            if release.date_text:
                parts.append(release.date_text)
            if release.size:
                parts.append(core.format_size(release.size))
            self.version_combo.addItem("   ·   ".join(parts), release)
        self.version_combo.blockSignals(False)
        self.version_combo.setCurrentIndex(0)
        self.on_version_changed(0)

    def selected_release(self):
        return self.version_combo.currentData()

    def _action_word(self):
        release = self.selected_release()
        inst = self.installation
        if not release or not inst or not self._same_location(inst):
            return "Install"
        if inst.version is None or release.version > inst.version:
            return "Update"
        if release.version == inst.version:
            return "Reinstall"
        return "Install"

    def _same_location(self, inst):
        target = core.app_path(core.normalize_install_dir(self.path_input.text() or "."))
        return os.path.normcase(target) == os.path.normcase(inst.path)

    def on_version_changed(self, index):
        release = self.selected_release()
        if not release:
            return
        body = (_flatten_headings(release.notes)
                or "_No release notes were published for this version._")
        self.notes.setMarkdown(f"**What's new in v{release.version_text}**\n\n{body}")

        inst = self.installation
        message = ""
        if release is not self.releases[0]:
            message = ("This is an older version. It will offer to update to "
                       f"v{self.releases[0].version_text} each time it starts.")
            if inst and inst.version and release.version < inst.version and self._same_location(inst):
                message = (f"This replaces the installed {inst.version_text} with an older "
                           f"version, which will offer to update to "
                           f"v{self.releases[0].version_text} each time it starts.")
        self.version_notice_label.setText(message)
        self.version_notice.setVisible(bool(message))
        self.validate_location()

    def on_browse(self):
        start = self.path_input.text()
        while start and not os.path.isdir(start):
            start = os.path.dirname(start)
        folder = QFileDialog.getExistingDirectory(self, "Choose where to install", start)
        if folder:
            self.path_input.setText(core.normalize_install_dir(folder))

    def validate_location(self):
        text = self.path_input.text().strip()
        release = self.selected_release()
        c_ok = True
        if not text:
            state, detail, c_ok = FAIL, "Choose a folder.", False
        else:
            folder = core.normalize_install_dir(text)
            target = core.app_path(folder)
            if not core.folder_writable(folder):
                state, c_ok = FAIL, False
                detail = ("You do not have permission to install here. Choose a folder in "
                          "your user account, such as "
                          + ("~/Applications." if IS_MAC else "the default location."))
            else:
                space = system_check.check_disk_space(folder, release.space_needed() if release else 0)
                state, detail = space.status, space.detail
                if space.status == FAIL:
                    c_ok = False
                if IS_MAC and folder.startswith(os.path.expanduser("~/Desktop")):
                    state = WARN if state == PASS else state
                    detail += ". macOS may ask permission to use the Desktop folder."
                if c_ok:
                    detail = f"Installs to {target}\n{detail}"
        self.location_icon.set_state(state)
        self.location_detail.setText(detail)
        self.location_ok = c_ok
        if self.pages.currentIndex() == 1:
            self.update_buttons()

    # ------------------------------------------------------------ install

    def set_stage(self, index, state):
        for i, (icon, label) in enumerate(self.stage_rows):
            if i < index:
                icon.set_state(PASS)
                label.setStyleSheet("")
            elif i == index:
                icon.set_state(state)
                label.setStyleSheet("font-weight: bold;")
            else:
                icon.set_state("todo")
                label.setStyleSheet(f"color: {self.colors['faint']};")

    def start_install(self):
        release = self.selected_release()
        folder = core.normalize_install_dir(self.path_input.text())
        target = core.app_path(folder)
        if os.path.exists(target) and core.is_running(target):
            QMessageBox.information(
                self, "Close the tool first",
                f"{core.APP_NAME} is open. Close it, then press {self._action_word()} again.")
            return

        desktop_shortcut = self.desktop_checkbox.isChecked()
        remove_legacy = list(self.legacy) if (self.legacy and self.legacy_checkbox.isChecked()) else []
        download_dir = folder if not IS_MAC else tempfile.gettempdir()

        verb = {"Update": "Updating to", "Reinstall": "Reinstalling"}.get(self._action_word(), "Installing")
        self.progress_heading.setText(f"{verb} v{release.version_text}")
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_detail.setText("Connecting…")
        self.set_stage(0, "busy")
        self.go_to(2)

        def work(task):
            def on_progress(done, total, speed):
                task.report(("download", done, total, speed))
            path = core.download(release, download_dir, on_progress, task.cancelled)
            task.report(("stage", 1, "Checked against the published checksum."))
            task.report(("stage", 2, ""))
            # From here the swap must not be interrupted halfway.
            task.report(("no-cancel",))
            installed = core.install(
                release, path, folder,
                step=lambda text: task.report(("step", text)),
                desktop_shortcut=desktop_shortcut, remove_legacy=remove_legacy)
            task.report(("stage", 3, ""))
            return installed

        self.pending_folder = folder
        self.task = Task(work, self)
        self.task.reported.connect(self.on_install_report)
        self.task.succeeded.connect(self.on_install_done)
        self.task.failed.connect(self.on_install_failed)
        self.task.was_cancelled.connect(self.on_install_cancelled)
        self.task.start()

    def on_install_report(self, item):
        kind = item[0]
        if kind == "download":
            _, done, total, speed = item
            if total:
                self.progress_bar.setValue(int(done * 90 / total))
                left = (total - done) / speed if speed else 0
                eta = f"  ·  about {int(left) + 1} s left" if speed and left < 3600 else ""
                self.progress_detail.setText(
                    f"{core.format_size(done)} of {core.format_size(total)}"
                    f"  ·  {core.format_size(speed)}/s{eta}")
            else:
                self.progress_bar.setRange(0, 0)
                self.progress_detail.setText(f"{core.format_size(done)} downloaded")
        elif kind == "stage":
            _, index, text = item
            self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue({1: 92, 2: 94, 3: 98}.get(index, 90))
            self.set_stage(index, "busy")
            if text:
                self.progress_detail.setText(text)
        elif kind == "step":
            text = item[1]
            self.progress_detail.setText(text)
            if text.startswith(("Creating", "Registering", "Removing")):
                self.set_stage(3, "busy")
        elif kind == "no-cancel":
            self.cancel_btn.setEnabled(False)

    def on_install_done(self, path):
        self.installed_path = path
        self.progress_bar.setValue(100)
        self.set_stage(4, PASS)
        release = self.selected_release()
        tips = []
        if IS_MAC:
            tips.append("Find it in Launchpad or in the Applications folder. The first time it "
                        "works on a spreadsheet, macOS will ask to let it control Microsoft "
                        "Excel; choose OK.")
        else:
            tips.append("Find it in the Start menu"
                        + (" or on your Desktop" if self.desktop_checkbox.isChecked() else "")
                        + ". Remove it any time from Settings > Apps > Installed apps.")
        tips.append("New versions are offered automatically when the tool starts.")
        self.show_finish(
            True, "Installation complete",
            f"{core.APP_NAME} v{release.version_text} is installed in\n{os.path.dirname(path)}",
            tips="\n\n".join(tips), launch=True)
        # Reflect the new state if the user goes back to install again.
        self.installation = core.Installation(path, release.version)
        self.legacy = [] if self.legacy_checkbox.isChecked() else self.legacy

    def _remove_empty_folder(self):
        """A first install that failed or was cancelled should not leave an
        empty folder behind."""
        folder = getattr(self, "pending_folder", None)
        try:
            if folder and os.path.isdir(folder) and not os.listdir(folder):
                os.rmdir(folder)
        except OSError:
            pass

    def on_install_failed(self, message):
        self._remove_empty_folder()
        self.show_finish(False, "Installation failed",
                         message + "\n\nNothing was changed; any version you already had "
                                   "is still installed.", retry=True)

    def on_install_cancelled(self):
        self._remove_empty_folder()
        self.go_to(1)
        self.footer_note.setText("Installation cancelled. Nothing was changed.")

    def show_finish(self, ok, title, text, tips="", launch=False, retry=False):
        c = self.colors
        color = c["pass"] if ok else c["fail"]
        self.finish_icon.setStyleSheet(
            f"background-color: {color}; color: white; border-radius: 28px; font-size: 28px; font-weight: bold;")
        self.finish_icon.setText("✓" if ok else "✕")
        self.finish_title.setText(title)
        self.finish_text.setText(text)
        self.finish_tips.setText(tips)
        self.finish_tips.setVisible(bool(tips))
        self.launch_checkbox.setVisible(launch)
        self.reveal_btn.setVisible(launch and bool(self.installed_path))
        self.finish_ok = ok
        self.finish_can_retry = retry
        self.go_to(3)

    # ------------------------------------------------------------ uninstall

    def on_uninstall(self):
        inst = self.installation
        if not inst:
            return
        answer = QMessageBox.question(
            self, f"Uninstall {core.APP_NAME}?",
            f"Remove {core.APP_NAME} {inst.version_text} from\n{inst.folder}?\n\n"
            "Your workbooks and data files are not touched.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if answer != QMessageBox.StandardButton.Yes:
            return
        self.uninstall_btn.setEnabled(False)
        self.task = Task(lambda task: core.uninstall(inst), self)

        def done(_):
            self.installation = None
            self.installed_path = None
            self.uninstall_btn.setEnabled(True)
            self.show_finish(True, "Uninstalled",
                             f"{core.APP_NAME} has been removed from this computer.")

        def failed(message):
            self.uninstall_btn.setEnabled(True)
            QMessageBox.warning(self, "Could not uninstall", message)

        self.task.succeeded.connect(done)
        self.task.failed.connect(failed)
        self.task.start()

    # ------------------------------------------------------------ smoke test

    def _finish_smoke_test(self):
        print("SMOKE TEST OK: installer window opened", flush=True)
        QApplication.instance().quit()
