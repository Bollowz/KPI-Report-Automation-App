"""
The questions the report logic asks mid-way (main.ask_column / choose_call_counting), as Qt dialogs.

QtAsker is passed to main.py's functions as `parent_root`. They run in a worker thread; each question is sent to
the GUI thread (signal) and the worker waits until it is answered, as the tkinter dialogs did.
"""
import os
import threading

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QHBoxLayout, QMessageBox, QPushButton, QScrollArea,
    QVBoxLayout, QWidget,
)

import pandas as pd

import config
import main as core

from .theme import ltr
from .widgets import SeverityCard, card, label, shadow


class _Dialog(QDialog):
    def __init__(self, parent, title: str, width: int = 620):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setObjectName("page")
        self.setMinimumWidth(width)
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(20, 18, 20, 16)
        self.lay.setSpacing(14)


class ColumnDialog(_Dialog):
    """'Column Mapping Required' (main.prompt_user_for_column): pick the column a metric is in."""

    def __init__(self, parent, file_label, sheet_name, metric_key, aliases_tried, available_cols):
        super().__init__(parent, "Column Mapping Required")
        self.all_cols = [str(c) for c in available_cols]
        clean = [c for c in self.all_cols if not c.startswith("Unnamed:")]
        self.clean_cols = clean or self.all_cols
        self.result_value = (None, False)

        self.lay.addWidget(SeverityCard(
            "check", "", title="Could not match a column header automatically",
            lines=[("detail", f"File: {file_label}"), ("detail", f"Sheet: '{sheet_name}'"),
                   ("detail", f"Metric: '{metric_key}'   (tried: {', '.join(map(str, aliases_tried))})")]))
        box, bl = card()
        bl.addWidget(label("Choose the column from this sheet:", "fieldLabel"))
        self.combo = QComboBox()
        bl.addWidget(self.combo)
        self.show_all = QCheckBox("Show 'Unnamed' columns")
        self.show_all.toggled.connect(self._fill)
        bl.addWidget(self.show_all)
        self.remember = QCheckBox("Remember this column name for future runs (learned_aliases.json)")
        self.remember.setChecked(True)
        bl.addWidget(self.remember)
        self.lay.addWidget(box)
        self._fill()

        row = QHBoxLayout()
        row.addStretch(1)
        cancel = QPushButton("Cancel")
        cancel.setObjectName("secondary")
        cancel.clicked.connect(self.reject)
        ok = QPushButton("Confirm selection")
        ok.setObjectName("primary")
        ok.setDefault(True)
        ok.clicked.connect(self._confirm)
        row.addWidget(cancel)
        row.addWidget(ok)
        self.lay.addLayout(row)

    def _fill(self):
        current = self.combo.currentData()
        self.combo.clear()
        for c in (self.all_cols if self.show_all.isChecked() else self.clean_cols):
            self.combo.addItem(ltr(c), c)
        i = self.combo.findData(current)
        self.combo.setCurrentIndex(max(i, 0))

    def _confirm(self):
        self.result_value = (self.combo.currentData(), self.remember.isChecked())
        self.accept()


class CallCountingDialog(_Dialog):
    """'Drive Test Anomaly - Call Events Logged Twice' (main.choose_call_counting): 'dedup' or 'raw'."""

    def __init__(self, parent, file_label, analysis, raw_text, dedup_text):
        super().__init__(parent, "Drive Test Anomaly - Call Events Logged Twice", width=760)
        self.choice = "raw"  # closing the window = as recorded, like the tkinter dialog
        lines = [("bad" if line.startswith("EVERY") else "detail", f"•  {line}")
                 for line in core.describe_call_log(analysis)]
        self.lay.addWidget(SeverityCard("warn", file_label,
                                        title="⚠  The call events look logged twice (drive test software glitch?)",
                                        lines=lines))
        self.lay.addWidget(label("Which numbers go into the report?", "cardTitle"))
        for value, title, text, kind in (("dedup", "✓  Remove the duplicates (recommended)", dedup_text, "ok"),
                                         ("raw", "As recorded in the sheet", raw_text, "check")):
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(0, 0, 0, 0)
            rl.setSpacing(14)
            b = QPushButton(title)
            b.setObjectName("primary" if value == "dedup" else "secondary")
            b.setMinimumWidth(300)
            b.clicked.connect(lambda _=False, v=value: self._pick(v))
            if value == "dedup":
                b.setDefault(True)
                shadow(b, blur=16, dy=3, alpha=50)
            rl.addWidget(b)
            rl.addWidget(label(text, "noticeText", wrap=True), 1)
            self.lay.addWidget(row)
        self.lay.addWidget(label(f"An event that repeats less than {analysis['window']:g} s after the same event "
                                 f"is taken as a copy (config: duplicate_event_seconds).", "hint", wrap=True))

    def _pick(self, value: str):
        self.choice = value
        self.accept()


class _NoWheelCombo(QComboBox):
    """The mouse wheel scrolls the list it is in, never silently changes a choice (as in the tkinter window)."""

    def wheelEvent(self, event):
        event.ignore()


class ReviewDialog(_Dialog):
    """'Confirm New Sheet / Column Names' (main.review_match_guesses): keep each guess or pick the right name."""

    def __init__(self, parent, guesses: list):
        super().__init__(parent, "Confirm New Sheet / Column Names", width=900)
        self.setMinimumHeight(560)
        self.guesses, self.result_value = guesses, None
        self.lay.addWidget(SeverityCard(
            "info", "These names are not in your lists yet. Check each one: keep the suggestion if it is right, "
                    "or pick the correct one. Everything you confirm is saved to learned_aliases.json, so next "
                    "time it is matched without asking.", title=f"{len(guesses)} name(s) to confirm"))
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        il = QVBoxLayout(inner)
        il.setContentsMargins(2, 2, 8, 2)
        il.setSpacing(10)
        self.combos = []
        for g in guesses:
            box, bl = card(core._guess_title(g))
            bl.setSpacing(6)
            bl.addWidget(label(f"Your names: {', '.join(repr(n) for n in core.known_names(g))}", "hint", wrap=True))
            bl.addWidget(label(f"File(s): {', '.join(g['files'])}", "hint", wrap=True))
            row = QHBoxLayout()
            row.setSpacing(10)
            lead = label("Suggested →" if g["guess"] else "No match found - pick one →", "fieldLabel")
            lead.setStyleSheet(f"color: {'#B25900' if g['guess'] else '#C62828'};")
            row.addWidget(lead)
            combo = _NoWheelCombo()
            combo.setFocusPolicy(Qt.StrongFocus)
            if not g["guess"]:
                combo.addItem("", "")
            for o in g["options"]:
                combo.addItem(ltr(str(o)), o)
            combo.setCurrentIndex(max(combo.findData(g["guess"]), 0))
            row.addWidget(combo, 1)
            bl.addLayout(row)
            il.addWidget(box)
            self.combos.append(combo)
        il.addStretch(1)
        scroll.setWidget(inner)
        self.lay.addWidget(scroll, 1)

        row = QHBoxLayout()
        row.addStretch(1)
        cancel = QPushButton("Cancel")
        cancel.setObjectName("secondary")
        cancel.clicked.connect(self.reject)
        ok = QPushButton("Save && Continue")
        ok.setObjectName("primary")
        ok.clicked.connect(self._confirm)
        row.addWidget(cancel)
        row.addWidget(ok)
        self.lay.addLayout(row)

    def _confirm(self):
        missing = [core._guess_title(g) for g, c in zip(self.guesses, self.combos) if not c.currentData()]
        if missing:
            QMessageBox.warning(self, "Pick a Name", "Please pick a name for:\n\n" + "\n".join(missing))
            return
        self.result_value = [(g, c.currentData()) for g, c in zip(self.guesses, self.combos)]
        self.accept()


class ReportTypeDialog(_Dialog):
    """tkinter ask_report_type: 2G-3G or 2G-4G when nothing tells the type (no DT file, no last year's report)."""

    def __init__(self, parent):
        super().__init__(parent, "Report Type", width=480)
        self.choice = None
        self.lay.addWidget(label("There is no Drive Test file and no last year's KPI report to tell the report type "
                                 "from. Which report is this?", "noticeText", wrap=True))
        row = QHBoxLayout()
        row.setSpacing(10)
        for name in config.TEMPLATES:
            b = QPushButton(name)
            b.setObjectName("primary")
            b.clicked.connect(lambda _=False, n=name: self._pick(n))
            row.addWidget(b)
        row.addStretch(1)
        cancel = QPushButton("Cancel")
        cancel.setObjectName("secondary")
        cancel.clicked.connect(self.reject)
        row.addWidget(cancel)
        self.lay.addLayout(row)

    def _pick(self, name):
        self.choice = name
        self.accept()


class PeriodDialog(_Dialog):
    """
    tkinter _show_period_warnings: the final report's period does not match the Weekly data. 'Use the Weekly
    dates' writes them into the final report (main.set_final_period); `fixed` = [(path, changes)] it made.
    """

    def __init__(self, parent, items: list, fixes: dict):
        super().__init__(parent, "Period Mismatch", width=680)
        self.fixes, self.fixed = fixes, []
        gap = config.FINAL_REPORT.get("period_max_gap_days", 7)
        lines = []
        for it in items:
            lines += [("bad", it[0])] + [("detail", t) for t in str(it[1]).splitlines() if t.strip()]
        self.lay.addWidget(SeverityCard(
            "warn", "", title=f"The final report (نهائي) period does not match the Weekly OSS data ({gap}+ days apart)",
            lines=lines))
        dates = sorted({(core._d(pd.Timestamp(s).date()), core._d(pd.Timestamp(e).date()))
                        for _, s, e in fixes.values()})
        hint = ("The reports were still generated. Check the Weekly file (missing weeks?), or press the blue button "
                f"to write the Weekly dates ({', '.join(f'{s} → {e}' for s, e in dates)}) into the final report "
                f"instead." if fixes else
                "The reports were still generated. Check the Weekly file (missing weeks?) or the period written in "
                "the final report.")
        self.lay.addWidget(label(hint, "hint", wrap=True))
        row = QHBoxLayout()
        row.addStretch(1)
        if fixes:
            use = QPushButton("📅  Use the Weekly dates in the final report")
            use.setObjectName("primary")
            use.clicked.connect(self._use_weekly)
            row.addWidget(use)
        keep = QPushButton("Keep as it is")
        keep.setObjectName("secondary")
        keep.setDefault(not fixes)
        keep.clicked.connect(self.reject)
        row.addWidget(keep)
        self.lay.addLayout(row)

    def _use_weekly(self):
        done = []
        for path, start, end in self.fixes.values():
            try:
                changes = core.set_final_period(path, start, end)
            except PermissionError:
                QMessageBox.critical(self, "File Is Open", f"Close this file in Word and press the button again:\n\n"
                                                           f"{path}")
                return
            except Exception as e:
                QMessageBox.critical(self, "Period Not Changed", f"{os.path.basename(path)}:\n{e}")
                return
            done.append((path, changes))
        self.fixed = done
        self.accept()


class QtAsker(QObject):
    """The `parent_root` main.py's logic gets from the Qt window: ask_column / ask_call_counting / ...."""
    _ask = Signal(object)
    progressed = Signal(str, object)  # (text, 0..1 or None): the status bar's progress (never waits)

    def __init__(self, window):
        super().__init__()
        self.window = window
        self._ask.connect(self._on_ask, Qt.QueuedConnection)

    def _call(self, fn, *args):
        if QThread.currentThread() is self.thread():  # already on the GUI thread
            return fn(*args)
        req = {"fn": fn, "args": args, "done": threading.Event()}
        self._ask.emit(req)
        req["done"].wait()
        if "error" in req:
            raise req["error"]
        return req["result"]

    def _on_ask(self, req):
        QApplication.setOverrideCursor(Qt.ArrowCursor)  # the window shows a busy cursor while the work runs
        try:
            req["result"] = req["fn"](*req["args"])
        except Exception as e:
            req["error"] = e
        finally:
            QApplication.restoreOverrideCursor()
            req["done"].set()

    def ask_column(self, file_label, sheet_name, metric_key, aliases_tried, available_cols):
        def ask():
            d = ColumnDialog(self.window, file_label, sheet_name, metric_key, aliases_tried, available_cols)
            d.exec()
            return d.result_value
        return self._call(ask)

    def ask_review(self, guesses):
        def ask():
            d = ReviewDialog(self.window, guesses)
            d.exec()
            return d.result_value
        return self._call(ask)

    def ask_open_file(self, title: str, folder: str, filters: str) -> str:
        """A file to use ('' if cancelled) - e.g. the original .kmz when the job folder has none or several."""
        def ask():
            path, _ = QFileDialog.getOpenFileName(self.window, title, folder, filters)
            return os.path.normpath(path) if path else ""
        return self._call(ask)

    def progress(self, text: str, value=None):
        self.progressed.emit(text or "", value)

    def ask_yes_no(self, title: str, text: str) -> bool:
        return self._call(lambda: QMessageBox.question(self.window, title, text) == QMessageBox.Yes)

    def show_warning(self, title: str, text: str):
        self._call(lambda: QMessageBox.warning(self.window, title, text))

    def show_info(self, title: str, text: str):
        self._call(lambda: QMessageBox.information(self.window, title, text))

    def ask_pick_job(self, rows: list, labels: list, month_folder: str):
        """Download: the index of the Outlook job to download, None = cancelled."""
        from .download_dialogs import JobPickerDialog
        return self._call(lambda: JobPickerDialog(self.window, rows, labels, month_folder).run())

    def ask_project(self, res: dict, rows: list):
        """Download: the job's USO place when unsure ('Which USO Project?'), None = skipped."""
        from .download_dialogs import ProjectDialog
        return self._call(lambda: ProjectDialog(self.window, res, rows).run())

    def ask_years(self, plan: dict, text: str, folder: str) -> bool:
        """Multi-year: 'Report Years Found' - True = generate them."""
        from .download_dialogs import YearsDialog
        return self._call(lambda: YearsDialog(self.window, plan, text, folder).run())

    def show_error(self, title: str, text: str):
        self._call(lambda: QMessageBox.critical(self.window, title, text))

    def ask_report_type(self):
        def ask():
            d = ReportTypeDialog(self.window)
            d.exec()
            return d.choice
        return self._call(ask)

    def ask_period(self, items: list, fixes: dict) -> list:
        def ask():
            d = PeriodDialog(self.window, items, fixes)
            d.exec()
            return d.fixed
        return self._call(ask)

    def ask_call_counting(self, file_label, analysis, raw_text, dedup_text):
        def ask():
            d = CallCountingDialog(self.window, file_label, analysis, raw_text, dedup_text)
            d.exec()
            return d.choice
        return self._call(ask)
