"""
Metrics step: the Drive Test values against the thresholds in config.py (tkinter Step 3 and its big metrics window):
red flags, one tile per threshold check, every extracted value, and the guessed sheets / columns.
"""
import os
import re

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QGridLayout, QHBoxLayout, QVBoxLayout, QWidget

import main as core

from . import job as jobs
from .theme import ltr
from .widgets import MetricTile, SeverityCard, card, label, page_shell, pill

TILE_COLUMNS = 3
_VALUE = re.compile(r"^\s*([-+]?[\d.,]+)\s*(.*)$")


def split_value(text: str) -> tuple:
    """'16.66 Mbps' -> ('16.66', 'Mbps'), '100.00%' -> ('100.00', '%'), 'no data' -> ('—', '')."""
    m = _VALUE.match(text or "")
    return (m.group(1), m.group(2).strip()) if m else ("—", "")


def clean_message(text: str, file_name: str) -> str:
    """A warning without the file name (it is in the page title already): '[file | sheet] x' -> '[sheet] x'."""
    text = text.replace(core.RED_FLAG + ":", "").strip()
    if text.startswith(core.MINOR):
        text = text[len(core.MINOR):]
    text = re.sub(r"\s*\[[^\]]*\.xls[xm]?\]\s*$", "", text)  # tkinter strip_file: '... [file.xlsx]' at the end
    text = text.replace(f"[{file_name} | ", "[").replace(f"[{file_name}] ", "")
    return text.strip()


class MetricsPage(QWidget):
    def __init__(self, job: jobs.Job):
        super().__init__()
        self.job = job
        page, self.lay = page_shell("Metrics", "Drive Test values against the thresholds in config.py.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)
        self.parts = []  # rebuilt on every refresh
        self.refresh()

    def _add(self, widget):
        self.lay.insertWidget(self.lay.count() - 1, widget)
        self.parts.append(widget)

    def refresh(self):
        for w in self.parts:
            w.setParent(None)
            w.deleteLater()
        self.parts = []
        if self.lay.count() == 0 or self.lay.itemAt(self.lay.count() - 1).spacerItem() is None:
            self.lay.addStretch(1)

        job, m = self.job, self.job.metrics
        if core.no_dt_mode() and job.has_weekly():
            self._add(SeverityCard("info", "No drive test is on: the report is made from the Weekly data only, "
                                           "so there are no Drive Test values to check."))
            return
        if job.metrics_error:
            self._add(SeverityCard("warn", job.metrics_error, title="The Drive Test values could not be read"))
            return
        if not m:
            self._add(SeverityCard("note", "Load a Drive Test file in the Files step: its values show here, "
                                           "checked against the thresholds."))
            return

        name = os.path.basename(m["path"])
        checks = m["checks"]
        n_ok = sum(1 for c in checks if c[3] is True)
        n_bad = sum(1 for c in checks if c[3] is False)
        n_none = sum(1 for c in checks if c[3] is None)

        top = QWidget()
        tl = QHBoxLayout(top)
        tl.setContentsMargins(0, 0, 0, 0)
        tl.setSpacing(8)
        for text, kind, show in ((f"{n_ok} passed", "ok", True), (f"{n_bad} failed", "warn", n_bad),
                                 (f"{n_none} no data", "check", n_none),
                                 (f"🚩 {len(m['flags'])} red flag(s)", "warn", m["flags"]),
                                 (m["template"], "info", True)):
            if show:
                tl.addWidget(pill(text, kind))
        tl.addSpacing(8)
        tl.addWidget(label(ltr(name), "filePath"), 1)
        self._add(top)

        for f in m["flags"]:
            self._add(SeverityCard("problem", clean_message(f, name), title="🚩 RED FLAG"))

        if checks:
            tiles, tl2 = card("Thresholds", "From config.py: the report type's checks, the red flag % and the "
                                             "signal limit.")
            grid = QGridLayout()
            grid.setSpacing(14)
            for i, (lab, value, rule, ok) in enumerate(checks):
                number, unit = split_value(value)
                grid.addWidget(MetricTile(lab, number, unit, rule, ok), i // TILE_COLUMNS, i % TILE_COLUMNS)
            for c in range(TILE_COLUMNS):
                grid.setColumnStretch(c, 1)
            tl2.addLayout(grid)
            self._add(tiles)

        verdict = (SeverityCard("warn", f"✗  {n_bad + len(m['flags'])} thing(s) above the thresholds")
                   if n_bad or m["flags"] else SeverityCard("ok", "Every value is within the thresholds"))
        self._add(verdict)

        values, vl = card("All extracted values", "What goes into the report.")
        for line in core.describe_dt_metrics(m["metrics"]).splitlines()[1:]:
            lab = label(line, "noticeText", wrap=True)
            lab.setStyleSheet("font-family: Consolas, 'Cascadia Mono', monospace; font-size: 12px;")
            lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
            vl.addWidget(lab)
        self._add(values)

        if m["warnings"]:
            warns, wl = card(f"Guessed sheets / columns and notes ({len(m['warnings'])})",
                             "Yellow: worth a look. Orange: please check; new names are confirmed when you "
                             "generate.")
            wl.setSpacing(8)
            for w in m["warnings"]:
                wl.addWidget(SeverityCard("caution" if w.startswith(core.MINOR) else "check", clean_message(w, name)))
            self._add(warns)
