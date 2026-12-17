"""
The questions the report logic asks mid-way (main.ask_column / choose_call_counting), as Qt dialogs.

QtAsker is passed to main.py's functions as `parent_root`. They run in a worker thread; each question is sent to
the GUI thread (signal) and the worker waits until it is answered, as the tkinter dialogs did.
"""
import threading

from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QHBoxLayout, QPushButton, QVBoxLayout, QWidget,
)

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


class QtAsker(QObject):
    """The `parent_root` main.py's logic gets from the Qt window: ask_column / ask_call_counting."""
    _ask = Signal(object)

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

    def ask_call_counting(self, file_label, analysis, raw_text, dedup_text):
        def ask():
            d = CallCountingDialog(self.window, file_label, analysis, raw_text, dedup_text)
            d.exec()
            return d.choice
        return self._call(ask)
