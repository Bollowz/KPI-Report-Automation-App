"""Sheets step: which sheet of the Weekly file and of the Drive Test file holds each part of the data."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QComboBox, QGridLayout, QHBoxLayout, QVBoxLayout, QWidget

import main as core

from . import job as jobs
from .theme import ltr
from .widgets import SeverityCard, card, label, page_shell, pill, set_prop

STATE_PILLS = {  # state -> (pill kind, text)
    "known": ("ok", "✓ Known name"),
    "guessed": ("check", "Guessed"),
    "absent": ("warn", "Not in the file"),
    "nofile": ("info", "No file yet"),
}


class SheetRow(QWidget):
    """Label, sheet selector and a pill: known name / guessed (confirmed at Generate) / not in the file."""

    def __init__(self, on_pick):
        super().__init__()
        self.row = None
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        top = QHBoxLayout()
        self.name = label("", "fieldLabel")
        top.addWidget(self.name)
        top.addStretch(1)
        self.state = pill("", "ok")
        top.addWidget(self.state)
        lay.addLayout(top)
        self.combo = QComboBox()
        self.combo.setMinimumWidth(240)
        self.combo.activated.connect(lambda i: on_pick(self.row, self.combo.itemData(i)))
        lay.addWidget(self.combo)

    def show_row(self, row: dict):
        self.row = row
        self.name.setText(ltr(row["label"]))
        self.combo.clear()
        options = list(row["options"])
        if row["chosen"] not in options:  # no file yet / the chosen sheet is missing: still show the name
            self.combo.addItem(ltr(row["chosen"]), row["chosen"])
        for name in options:
            self.combo.addItem(ltr(name), name)
        self.combo.setCurrentIndex(self.combo.findData(row["chosen"]))
        self.combo.setEnabled(bool(options))
        kind, text = STATE_PILLS[row["state"]]
        self.state.setText(text)
        set_prop(self.state, "kind", kind)
        tips = {"guessed": "Not a known name for this sheet: you confirm it in the review window when you generate.",
                "absent": "This sheet is not in the file: choose the right one.",
                "nofile": "Choose the file in the Files step first."}
        self.state.setToolTip(tips.get(row["state"], ""))


class SheetsPage(QWidget):
    """The Sheets step. on_change() tells the main window (sidebar status) that a sheet was picked."""

    def __init__(self, job: jobs.Job, on_change):
        super().__init__()
        self.job, self.on_change = job, on_change
        page, lay = page_shell("Sheets", "Matched by name when a file is loaded. Change one here if the guess is "
                                         "wrong; new names are confirmed when you generate.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        weekly, wl = card("Weekly OSS", "The sheet with the weekly KPIs for the charts.")
        self.weekly_file = label("", "filePath")
        wl.addWidget(self.weekly_file)
        self.weekly_row = SheetRow(self.picked)
        self.weekly_row.setMaximumWidth(520)
        wl.addWidget(self.weekly_row)
        lay.addWidget(weekly)

        dt, self.dt_lay = card("Drive Test", "One sheet per part of the drive test report.")
        self.dt_file = label("", "filePath")
        self.dt_lay.addWidget(self.dt_file)
        self.dt_note = None
        self.dt_grid_host = QWidget()
        self.dt_grid = QGridLayout(self.dt_grid_host)
        self.dt_grid.setContentsMargins(0, 0, 0, 0)
        self.dt_grid.setHorizontalSpacing(28)
        self.dt_grid.setVerticalSpacing(16)
        self.dt_lay.addWidget(self.dt_grid_host)
        self.dt_rows = []
        lay.addWidget(dt)

        self.legend = SeverityCard("note", "“Guessed” = not a name seen before. It is used as it is, and the "
                                           "review window asks you to confirm it when you generate; then it is "
                                           "remembered.")
        lay.addWidget(self.legend)
        lay.addStretch(1)
        self.refresh()

    def picked(self, row: dict, name: str):
        if row is None or name is None:
            return
        jobs.set_sheet(self.job, row["section"], row["key"], name)
        self.refresh()
        self.on_change()

    def refresh(self):
        job = self.job
        rows = jobs.sheet_rows(job)
        self.weekly_file.setText(ltr(f"File: {jobs.os.path.basename(job.weekly)}") if job.weekly
                                 else "Choose the Weekly file in the Files step.")
        self.weekly_row.show_row(rows["weekly"])

        no_dt = core.no_dt_mode()
        if self.dt_note is not None:
            self.dt_note.setParent(None)
            self.dt_note = None
        if no_dt:
            self.dt_note = SeverityCard("info", "No drive test is on: these sheets are not used.")
        elif not job.dt:
            self.dt_note = SeverityCard("note", "Choose the Drive Test file in the Files step; its sheets are "
                                                "matched when it loads.")
        if self.dt_note is not None:
            self.dt_lay.insertWidget(1, self.dt_note)
        self.dt_file.setText(ltr(f"File: {jobs.os.path.basename(job.dt)}") if job.dt and not no_dt else "")
        self.dt_file.setVisible(bool(job.dt) and not no_dt)
        self.dt_grid_host.setVisible(not no_dt)

        # rebuild when the report type changed (other DT sheets), else update in place
        keys = [r["key"] for r in rows["dt"]]
        if keys != [r.row["key"] for r in self.dt_rows if r.row]:
            for r in self.dt_rows:
                r.setParent(None)
            self.dt_rows = []
            for i in range(len(keys)):
                r = SheetRow(self.picked)
                self.dt_grid.addWidget(r, i // 2, i % 2, Qt.AlignTop)
                self.dt_rows.append(r)
        for r, row in zip(self.dt_rows, rows["dt"]):
            r.show_row(row)
