"""
The new (PySide6) main window. Phase 2 of UI_REDESIGN_PLAN.md: ported step by step; the steps not ported yet
point to the tkinter app (python main.py), which stays the working app until the merge.

    .venv\\Scripts\\python.exe -m ui_qt.app [--weekly FILE] [--shots DIR]
"""
import os
import sys
import traceback

from PySide6.QtCore import QObject, QRunnable, Qt, QThreadPool, QTimer, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QFrame, QHBoxLayout, QMainWindow, QMessageBox, QProgressBar,
    QScrollArea, QStackedWidget, QVBoxLayout, QWidget,
)

from . import job as jobs
from .dialogs import QtAsker
from .files_step import FilesPage
from .ge_step import GoogleEarthPage
from .generate_step import GeneratePage
from .reply_step import ReplyPage
from .metrics_step import MetricsPage
from .sheets_step import SheetsPage
from .theme import build_qss, ltr, ui_font_family
from .widgets import SeverityCard, StepButton, card, label, page_shell, set_prop, shadow

STEPS = [  # (name, hint before anything is done)
    ("Download", "Outlook job"),
    ("Files", "Choose the Weekly file"),
    ("Sheets", "Weekly + DT sheets"),
    ("Metrics", "Drive test values"),
    ("Google Earth Map", "Export + screenshot"),
    ("Generate", "KPI + final report"),
    ("Reply", "Outlook Reply-All"),
]
FILES, SHEETS, METRICS, GOOGLE_EARTH, GENERATE, REPLY = 1, 2, 3, 4, 5, 6
PORTED = (FILES, SHEETS, METRICS, GOOGLE_EARTH, GENERATE, REPLY)


# ---------------------------------------------------------------- background work
class _Signals(QObject):
    done = Signal()
    failed = Signal(str)


class _Task(QRunnable):
    def __init__(self, fn, signals: _Signals):
        super().__init__()
        self.fn, self.signals = fn, signals

    def run(self):
        com = _com_init()  # Outlook (the KPI email date) is read from this thread
        try:
            self.fn()
        except Exception:
            self.signals.failed.emit(traceback.format_exc())
        else:
            self.signals.done.emit()
        finally:
            if com:
                com.CoUninitialize()


def _com_init():
    """COM must be set up in each thread that talks to Outlook / Word (pywin32). None if not available."""
    try:
        import pythoncom
    except ImportError:
        return None
    pythoncom.CoInitialize()
    return pythoncom


# ---------------------------------------------------------------- window parts
class Header(QFrame):
    """Gradient bar: job name, report type / output chips and the big Report year badge."""

    def __init__(self):
        super().__init__()
        self.setObjectName("header")
        self.setFixedHeight(128)
        shadow(self, blur=28, dy=6, alpha=55)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(26, 18, 18, 18)
        left = QVBoxLayout()
        left.setSpacing(6)
        left.addStretch(1)
        left.addWidget(label("JOB", "yearCaption"))
        self.name = label("", "jobName")
        left.addWidget(self.name)
        self.chips_row = QHBoxLayout()
        self.chips_row.setSpacing(8)
        self.chips_row.addStretch(1)  # chips go in front of it
        left.addLayout(self.chips_row)
        left.addStretch(1)
        lay.addLayout(left, 1)
        self.chips = []

        self.badge = QFrame()
        self.badge.setObjectName("yearBadge")
        self.badge.setMinimumWidth(300)
        b = QVBoxLayout(self.badge)
        b.setContentsMargins(22, 12, 22, 12)
        b.setSpacing(2)
        self.year_cap = label("REPORT YEAR", "yearCaption")
        self.year_name = label("", "yearName")
        self.year_dates = label("", "yearDates")
        for w in (self.year_cap, self.year_name, self.year_dates):
            w.setAlignment(Qt.AlignCenter)
            b.addWidget(w)
        lay.addWidget(self.badge)

    def show_job(self, job: jobs.Job):
        self.name.setText(ltr(os.path.basename(job.folder) if job.weekly else "No job loaded"))
        for c in self.chips:
            c.setParent(None)
        chips = []
        if job.weekly:
            chips.append(f"Report type: {job.template_name or jobs.core.active_template()}")
            if jobs.core.no_dt_mode():
                chips.append("No drive test")
            if job.output_folder():
                chips.append(f"Output: {job.output_folder()}")
        else:
            chips.append("Choose the Weekly OSS file in Files")
        self.chips = [label(c, "chip") for c in chips]
        for i, c in enumerate(self.chips):
            self.chips_row.insertWidget(i, c)

        year = jobs.report_year(job)
        set_prop(self.badge, "state", year["state"])
        if year["state"] == "none":
            self.year_name.setText("—")
            self.year_dates.setText("Not known yet")
        elif year["state"] == "fail":
            self.year_name.setText("⛔ " + year["name"])
            self.year_dates.setText(ltr(year["text"]))
        else:
            self.year_name.setText(ltr(year["name"]))
            self.year_dates.setText(year["dates"])
        self.year_dates.setVisible(bool(self.year_dates.text()))


class StatusBar(QFrame):
    """The last message (like the tkinter status line) and, while busy, a slim progress bar."""

    def __init__(self):
        super().__init__()
        self.setObjectName("progressCard")
        shadow(self, blur=18, dy=2, alpha=18)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 10, 18, 10)
        lay.setSpacing(6)
        self.text = label("", "statusText", wrap=True)
        lay.addWidget(self.text)
        self.bar = QProgressBar()
        self.bar.setTextVisible(False)
        self.bar.setRange(0, 0)  # busy: moving bar
        self.bar.hide()
        lay.addWidget(self.bar)

    def show_message(self, text: str, kind: str = "note"):
        self.text.setText(ltr(text))
        set_prop(self.text, "kind", kind)

    def busy(self, text: str):
        self.show_message(text, "info")
        self.bar.setRange(0, 0)  # moving until the work reports how far it is
        self.bar.show()

    def progress(self, text: str, value):
        """A step of a long job (main.ProgressWindow.step): text and 0..1 (None = only the text)."""
        if value is not None:
            self.bar.setRange(0, 100)
            self.bar.setValue(int(round(value * 100)))
        if text:
            pct = f"  ·  {self.bar.value()}%" if self.bar.maximum() else ""
            self.show_message(text + pct, "info")

    def idle(self):
        self.bar.hide()
        self.bar.setRange(0, 0)


def not_ported_page(name: str) -> QWidget:
    page, lay = page_shell(name, "This step is not in the new window yet.")
    c, cl = card()
    cl.addWidget(SeverityCard("info", "Use the classic window for this step for now:  .venv\\Scripts\\python.exe "
                                      "main.py", title="Coming in a later phase"))
    lay.addWidget(c)
    lay.addStretch(1)
    return page


# ---------------------------------------------------------------- main window
class MainWindow(QMainWindow):
    job_changed = Signal()

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Telecom Performance Report Generator")
        self.resize(1320, 860)
        self.job = jobs.Job()
        jobs.restore_word(self.job)
        self.asker = QtAsker(self)  # questions from the logic (column picker, call counting) as Qt dialogs
        self.job.ui = self.asker
        self.asker.progressed.connect(lambda text, value: self.status.progress(text, value))
        self._busy = False
        self._signals = None

        root = QWidget()
        root.setObjectName("page")
        self.setCentralWidget(root)
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        outer.addWidget(self._build_sidebar())

        main = QVBoxLayout()
        main.setContentsMargins(24, 20, 24, 18)
        main.setSpacing(18)
        self.header = Header()
        main.addWidget(self.header)
        self.stack = QStackedWidget()
        main.addWidget(self.stack, 1)
        self.status = StatusBar()
        main.addWidget(self.status)
        outer.addLayout(main, 1)

        for i, (name, _) in enumerate(STEPS):
            if i == FILES:
                self.files = FilesPage(self.job, self.run)
                self.stack.addWidget(self.files)
            elif i == SHEETS:
                self.sheets = SheetsPage(self.job, self.sheet_picked)
                self.stack.addWidget(self.sheets)
            elif i == METRICS:
                self.metrics = MetricsPage(self.job)
                self.stack.addWidget(self.metrics)
            elif i == GOOGLE_EARTH:
                self.ge = GoogleEarthPage(self.job, self.run, self.show_job)
                self.stack.addWidget(self.ge)
            elif i == GENERATE:
                self.generate = GeneratePage(self.job, self.run)
                self.stack.addWidget(self.generate)
            elif i == REPLY:
                self.reply = ReplyPage(self.job, self.run)
                self.stack.addWidget(self.reply)
            else:
                self.stack.addWidget(not_ported_page(name))
        self.select(FILES)
        self.show_job()

    def _build_sidebar(self) -> QWidget:
        side = QFrame()
        side.setObjectName("sidebar")
        side.setFixedWidth(248)
        lay = QVBoxLayout(side)
        lay.setContentsMargins(14, 20, 14, 16)
        lay.setSpacing(4)
        brand = QHBoxLayout()
        logo = label("KPI")
        logo.setFixedSize(36, 36)
        logo.setAlignment(Qt.AlignCenter)
        logo.setStyleSheet("border-radius: 10px; color: white; font-weight: 800; font-size: 12px;"
                           "background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #0F5C7E, stop:1 #1F6FD1);")
        names = QVBoxLayout()
        names.setSpacing(0)
        names.addWidget(label("Report Generator", "appName"))
        names.addWidget(label("Telecom performance", "appSub"))
        brand.addWidget(logo)
        brand.addSpacing(6)
        brand.addLayout(names, 1)
        lay.addLayout(brand)
        lay.addSpacing(22)
        lay.addWidget(label("  STEPS", "sideSection"))
        lay.addSpacing(4)
        self.step_group = QButtonGroup(side)
        self.steps = []
        for i, (name, hint) in enumerate(STEPS):
            btn = StepButton(name, hint if i in PORTED else "Not in the new window yet", "pending")
            self.step_group.addButton(btn, i)
            lay.addWidget(btn)
            self.steps.append(btn)
        self.step_group.idClicked.connect(self.stack_select)
        lay.addStretch(1)
        return side

    def stack_select(self, index: int):
        self.stack.setCurrentIndex(index)

    def select(self, index: int):
        self.steps[index].setChecked(True)
        self.stack.setCurrentIndex(index)

    # ---------- background work ----------
    def run(self, text: str, fn):
        """Runs fn (changes self.job) in a worker thread; the Files page waits, the bar moves; then refresh."""
        if self._busy:
            return
        self._busy = True
        self.stack.setEnabled(False)
        self.status.busy(text)
        QApplication.setOverrideCursor(Qt.BusyCursor)
        self.job.status = ("", "note")
        self._signals = _Signals()
        self._signals.done.connect(self._finished)
        self._signals.failed.connect(self._failed)
        QThreadPool.globalInstance().start(_Task(fn, self._signals))

    def _end(self):
        QApplication.restoreOverrideCursor()
        self._busy = False
        self.stack.setEnabled(True)
        self.status.idle()

    def _finished(self):
        self._end()
        errors, self.job.errors = self.job.errors, []
        for title, msg in errors:
            QMessageBox.warning(self, title, msg)
        self.show_job()
        if self.job.show_metrics:  # a new Drive Test file: its values first (tkinter opened its metrics window)
            self.job.show_metrics = False
            if self.job.metrics:
                self.select(METRICS)
        self.job_changed.emit()

    def _failed(self, details: str):
        self._end()
        self.show_job()
        self.status.show_message("Failed: unexpected error.", "warn")
        QMessageBox.critical(self, "Unexpected Error", details)
        self.job_changed.emit()

    def show_states(self):
        """The sidebar status of the ported steps."""
        self.steps[FILES].set_status(*jobs.files_state(self.job))
        self.steps[SHEETS].set_status(*jobs.sheets_state(self.job))
        self.steps[METRICS].set_status(*jobs.metrics_state(self.job))
        self.steps[GOOGLE_EARTH].set_status(*jobs.ge_state(self.job))
        self.steps[GENERATE].set_status(*jobs.generate_state(self.job))
        self.steps[REPLY].set_status(*jobs.reply_state(self.job))

    def sheet_picked(self, row: dict):
        """A sheet was picked in the Sheets step: a Drive Test sheet re-reads the metrics."""
        if row["section"] == "DT_CONFIG" and self.job.dt and not jobs.core.no_dt_mode():
            self.run("Reading the Drive Test values…", lambda: jobs.extract_metrics(self.job))
        else:
            self.show_states()

    def show_job(self):
        self.files.refresh()
        self.sheets.refresh()
        self.metrics.refresh()
        self.ge.refresh()
        self.generate.refresh()
        self.reply.refresh()
        self.header.show_job(self.job)
        self.show_states()
        text, kind = self.job.status
        if text:
            self.status.show_message(text, kind)


def main():
    args = sys.argv[1:]
    weekly = args[args.index("--weekly") + 1] if "--weekly" in args else None
    shots = args[args.index("--shots") + 1] if "--shots" in args else None
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    family = ui_font_family()
    app.setFont(QFont(family, 10))
    app.setStyleSheet(build_qss(family))
    win = MainWindow()
    win.show()

    if shots:
        os.makedirs(shots, exist_ok=True)

        def capture():
            win.grab().save(os.path.join(shots, "files.png"))
            inner = win.files.findChild(QScrollArea).widget()
            inner.grab(inner.rect().adjusted(0, 0, 0, inner.sizeHint().height() - inner.height())) \
                .save(os.path.join(shots, "files_full.png"))
            app.quit()

        if weekly:
            win.job_changed.connect(lambda: QTimer.singleShot(300, capture))
        else:
            QTimer.singleShot(600, capture)
    if weekly:
        QTimer.singleShot(100, lambda: win.files.load_weekly(os.path.abspath(weekly)))
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
