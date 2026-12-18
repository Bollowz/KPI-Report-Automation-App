"""Files step: Weekly / Drive Test / Word template, last year's reports, output year, report type, No Drive Test."""
import os

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QButtonGroup, QFileDialog, QFrame, QGridLayout, QHBoxLayout, QPushButton, QSizePolicy, QVBoxLayout,
    QWidget,
)

import config
import main as core

from . import job as jobs
from .theme import ltr
from .widgets import NoWheelCombo, SeverityCard, ToggleSwitch, card, divider, label, page_shell, pill, set_prop


class FileRow(QWidget):
    """One input file: type icon, label, file name, its folder, a state pill and a Choose / Change button."""

    def __init__(self, icon: str, color: str, kind_label: str, on_click):
        super().__init__()
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 2, 0, 2)
        lay.setSpacing(14)
        ic = label(icon, "fileIcon")
        ic.setFixedSize(40, 40)
        ic.setAlignment(Qt.AlignCenter)
        tint = QColor(color)
        ic.setStyleSheet(f"background: rgba({tint.red()},{tint.green()},{tint.blue()},0.12); color: {color};")
        lay.addWidget(ic, 0, Qt.AlignTop)
        col = QVBoxLayout()
        col.setSpacing(1)
        col.addWidget(label(kind_label, "fieldLabel"))
        self.name = label("", "fileName", wrap=True)
        self.name.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.where = label("", "filePath", wrap=True)
        self.msg = label("", "fileMsg", wrap=True)
        for w in (self.name, self.where, self.msg):
            col.addWidget(w)
        lay.addLayout(col, 1)
        self.state = pill("", "ok")
        lay.addWidget(self.state, 0, Qt.AlignVCenter)
        self.button = QPushButton("Choose…")
        self.button.setObjectName("secondary")
        self.button.setCursor(Qt.PointingHandCursor)
        self.button.clicked.connect(on_click)
        lay.addWidget(self.button, 0, Qt.AlignVCenter)

    def show_file(self, path: str, empty_text: str, state=("", ""), msg: str = "", msg_kind: str = ""):
        has = bool(path)
        self.name.setText(ltr(os.path.basename(path) if has else empty_text))
        self.name.setToolTip(path)
        set_prop(self.name, "empty", "false" if has else "true")
        self.where.setText(ltr(short_folder(os.path.dirname(path))) if has else "")
        self.where.setVisible(has)
        self.msg.setText(ltr(msg))
        self.msg.setVisible(bool(msg))
        set_prop(self.msg, "kind", msg_kind)
        kind, text = state
        self.state.setText(text)
        set_prop(self.state, "kind", kind or "info")
        self.state.setVisible(bool(text))
        self.button.setText("Change…" if has else "Choose…")


def fixed_width(widget, width: int):
    widget.setFixedWidth(width)
    return widget


def short_folder(folder: str) -> str:
    """'…\\11\\job name': the last two folders (the full path is in the tooltip-free status line when needed)."""
    parts = os.path.normpath(folder).split(os.sep)
    return folder if len(parts) <= 3 else "…\\" + "\\".join(parts[-2:])


class Segmented(QWidget):
    """A row of choices (one checked). changed(value) when the user picks another."""
    changed = Signal(object)

    def __init__(self, options: list):  # [(text, value)]
        super().__init__()
        outer = QHBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        frame = QFrame()
        frame.setObjectName("segment")
        lay = QHBoxLayout(frame)
        lay.setContentsMargins(3, 3, 3, 3)
        lay.setSpacing(2)
        self.group = QButtonGroup(frame)
        self.values = []
        for i, (text, value) in enumerate(options):
            b = QPushButton(text)
            b.setCheckable(True)
            b.setCursor(Qt.PointingHandCursor)
            self.group.addButton(b, i)
            self.values.append(value)
            lay.addWidget(b)
        self.group.idClicked.connect(lambda i: self.changed.emit(self.values[i]))
        outer.addWidget(frame)
        self.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)

    def set_value(self, value):
        i = self.values.index(value) if value in self.values else 0
        self.group.button(i).setChecked(True)


class FilesPage(QWidget):
    """
    The Files step. Every action runs through `run(text, fn)` given by the main window: fn changes the Job in a
    worker thread, then refresh() shows the result.
    """

    def __init__(self, job: jobs.Job, run):
        super().__init__()
        self.job, self.run = job, run
        page, lay = page_shell("Files", "The Weekly OSS file starts a job: the Drive Test file and last year's "
                                        "reports are found next to it.")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.addWidget(page)

        files, fl = card("Input files", "Weekly OSS export, drive test export and the Word template.")
        self.weekly_row = FileRow("XLS", "#1E7B34", "Weekly OSS report (.xlsx)", self.browse_weekly)
        self.dt_row = FileRow("DT", "#B25900", "Drive Test report (.xlsx)", self.browse_dt)
        self.word_row = FileRow("DOC", "#1F6FD1", "Word template (.docx)", self.browse_word)
        fl.addWidget(self.weekly_row)
        fl.addWidget(divider())
        fl.addWidget(self.dt_row)
        fl.addWidget(divider())
        fl.addWidget(self.word_row)
        lay.addWidget(files)

        reports, self.reports_lay = card("Last year's reports",
                                         "Copied and moved on one year: the KPI report and the final report (نهائى).")
        self.reports_lay.setSpacing(10)
        self.report_cards = []
        lay.addWidget(reports)

        out, ol = card("Output", "Which year the reports are made for, and which report type.")
        grid = QGridLayout()
        grid.setHorizontalSpacing(24)
        grid.setVerticalSpacing(8)
        grid.setColumnStretch(1, 1)
        grid.setColumnMinimumWidth(0, 120)
        grid.setColumnStretch(0, 0)
        grid.addWidget(fixed_width(label("Output year", "fieldLabel"), 120), 0, 0)
        self.year_combo = NoWheelCombo()
        self.year_combo.addItem("Auto (next year)", jobs.AUTO)
        for i, name in enumerate(config.PREVIOUS_REPORT["ordinals"]):
            self.year_combo.addItem(ltr(f"السنة {name}"), i)
        self.year_combo.setMinimumWidth(260)
        self.year_combo.activated.connect(self.year_changed)
        grid.addWidget(self.year_combo, 0, 1, Qt.AlignLeft)
        grid.addWidget(label("Applies to both reports' file names and the year words inside them", "hint"),
                       1, 1)
        grid.setRowMinimumHeight(2, 8)
        grid.addWidget(fixed_width(label("Report type", "fieldLabel"), 120), 3, 0)
        self.type_seg = Segmented([("Auto", jobs.AUTO)] + [(n, n) for n in config.TEMPLATES])
        self.type_seg.changed.connect(self.type_changed)
        grid.addWidget(self.type_seg, 3, 1, Qt.AlignLeft)
        self.type_hint = label("", "hint", wrap=True)
        grid.addWidget(self.type_hint, 4, 1)
        self.template_note = label("", "hint", wrap=True)
        grid.addWidget(self.template_note, 5, 1)
        grid.setRowMinimumHeight(6, 8)
        grid.addWidget(fixed_width(label("No drive test", "fieldLabel"), 120), 7, 0)
        nodt = QHBoxLayout()
        nodt.setSpacing(10)
        self.no_dt = ToggleSwitch(core.no_dt_mode())
        self.no_dt.clicked.connect(self.no_dt_changed)
        nodt.addWidget(self.no_dt)
        nodt.addWidget(label("The drive test was not possible (e.g. security reasons): uses the …_no_kpi.docx "
                             "template and leaves out last year's drive test part", "hint", wrap=True), 1)
        grid.addLayout(nodt, 7, 1)
        ol.addLayout(grid)
        lay.addWidget(out)
        lay.addStretch(1)
        self.refresh()

    # ---------- user actions ----------
    def browse_weekly(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Weekly OSS Excel File", self._start_dir(self.job.weekly),
                                              "Excel Files (*.xlsx *.xls)")
        if path:
            self.load_weekly(os.path.normpath(path))

    def load_weekly(self, path: str, dt_path: str = None):
        self.run(f"Reading {os.path.basename(path)} and its job folder…",
                 lambda: jobs.load_weekly(self.job, path, dt_path))

    def browse_dt(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Drive Test Excel File",
                                              self._start_dir(self.job.dt or self.job.weekly),
                                              "Excel Files (*.xlsx *.xls)")
        if path:
            self.run(f"Reading {os.path.basename(path)}…", lambda: jobs.choose_dt(self.job, os.path.normpath(path)))

    def browse_word(self):
        path, _ = QFileDialog.getOpenFileName(self, "Select Word Template File", self._start_dir(self.job.word),
                                              "Word Documents (*.docx)")
        if path:
            jobs.set_word(self.job, os.path.normpath(path))
            self.refresh()

    def year_changed(self, index: int):
        self.job.target_idx = self.year_combo.itemData(index)
        self.run("Finding last year's reports for that year…", lambda: jobs.refresh_reports(self.job))

    def type_changed(self, value):
        self.run("Switching the report type…", lambda: jobs.set_template_choice(self.job, value))

    def no_dt_changed(self, on: bool):
        self.run("Looking for the Drive Test file…" if not on else "Switching to Weekly data only…",
                 lambda: jobs.set_no_dt(self.job, on))

    @staticmethod
    def _start_dir(path: str) -> str:
        folder = os.path.dirname(path) if path else ""
        return folder if folder and os.path.isdir(folder) else ""

    # ---------- show the job ----------
    def refresh(self):
        job = self.job
        self.weekly_row.show_file(job.weekly, "Not chosen yet: choose the Weekly OSS file to start",
                                  ("ok", "✓ Loaded") if job.weekly else ("", ""))
        if core.no_dt_mode():
            self.dt_row.show_file("", "Not needed: No drive test is on", ("info", "Not needed"))
        else:
            self.dt_row.show_file(job.dt, "Not found yet" if job.weekly else "Found next to the Weekly file",
                                  job.dt_state if job.dt or job.dt_state[1] else ("", ""), job.dt_message,
                                  "ok" if job.dt_message.startswith("✎") else "")
        word_ok = bool(job.word) and os.path.isfile(job.word)
        self.word_row.show_file(job.word, "Not chosen yet", ("ok", "✓ Found") if word_ok else
                                (("warn", "Missing") if job.word else ("", "")))

        for c in self.report_cards:
            c.setParent(None)
            c.deleteLater()
        self.report_cards = []
        notices = [n for n in (job.prev_notice, job.final_notice) if n]
        if not job.weekly:
            notices = [jobs.Notice("note", "", "Found when the Weekly file is chosen (same folder).")]
        for n in notices:
            w = SeverityCard(n.kind, n.text, title=n.title, lines=n.lines)
            self.reports_lay.addWidget(w)
            self.report_cards.append(w)

        i = self.year_combo.findData(job.target_idx)
        self.year_combo.setCurrentIndex(max(i, 0))
        self.type_seg.set_value(job.template_choice)
        name = job.template_name or core.active_template()
        self.type_hint.setText(ltr(f"{name}  ·  {job.template_why}" if job.template_why else f"{name} (default)"))
        style, text = job.template_note or ("", "")
        self.template_note.setText(ltr(text))
        self.template_note.setVisible(bool(text))
        set_prop(self.template_note, "kind", style)
        if self.no_dt.isChecked() != core.no_dt_mode():
            self.no_dt.set_on(core.no_dt_mode())
