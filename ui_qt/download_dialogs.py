"""
The Download step's dialogs (tkinter open_download_dialog / pick_project / offer_multi_year windows).
They only get plain text and dicts: the Outlook objects stay in the worker thread.
"""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QAbstractItemView, QHBoxLayout, QHeaderView, QLineEdit, QPushButton, QScrollArea, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

import main as core

from .dialogs import _Dialog
from .theme import ltr
from .widgets import card, divider, label

TABLE_QSS = """
QTableWidget { background: #FFFFFF; border: 1px solid #E3E9EE; border-radius: 10px; gridline-color: #EEF2F5;
               font-size: 12px; selection-background-color: #E4EFF5; selection-color: #1A2B33; }
QHeaderView::section { background: #F4F7F9; color: #42525C; font-weight: 700; font-size: 11px; border: none;
                       border-bottom: 1px solid #E3E9EE; padding: 6px 8px; }
"""


def _table(headers: list) -> QTableWidget:
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.setStyleSheet(TABLE_QSS)
    t.verticalHeader().hide()
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setSelectionMode(QAbstractItemView.SingleSelection)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setAlternatingRowColors(False)
    t.setShowGrid(False)
    t.setWordWrap(False)
    return t


def _cell(text, align=Qt.AlignLeft) -> QTableWidgetItem:
    it = QTableWidgetItem(ltr(str(text)))
    it.setTextAlignment(align | Qt.AlignVCenter)
    it.setToolTip(str(text))
    return it


def _buttons(dialog, ok_text: str, ok, cancel_text: str = "Cancel", left=None) -> QHBoxLayout:
    row = QHBoxLayout()
    if left is not None:
        row.addWidget(left, 1)
    else:
        row.addStretch(1)
    cancel = QPushButton(cancel_text)
    cancel.setObjectName("secondary")
    cancel.clicked.connect(dialog.reject)
    b = QPushButton(ok_text)
    b.setObjectName("primary")
    b.setDefault(True)
    b.clicked.connect(ok)
    row.addWidget(cancel)
    row.addWidget(b)
    return row


class JobPickerDialog(_Dialog):
    """'Download Job from Outlook': the jobs (emails with attachments grouped by subject), details of the selected."""

    def __init__(self, parent, rows: list, labels: list, month_folder: str):
        super().__init__(parent, "Download Job from Outlook", width=1080)
        self.setMinimumHeight(620)
        self.rows, self.choice = rows, None
        self.lay.addWidget(label(f"Searched Outlook folders:  {'   +   '.join(labels)}        "
                                 f"New folders are created in:  {month_folder}", "fieldLabel", wrap=True))
        self.table = _table(["Latest email", "Subject → folder name", "Mail folder", "Emails", "Files", "Job folder"])
        for r in rows:
            i = self.table.rowCount()
            self.table.insertRow(i)
            for c, (key, align) in enumerate((("date", Qt.AlignLeft), ("subject", Qt.AlignRight),
                                              ("mailfolder", Qt.AlignCenter), ("emails", Qt.AlignCenter),
                                              ("files", Qt.AlignCenter), ("folder", Qt.AlignLeft))):
                self.table.setItem(i, c, _cell(r[key], align))
        h = self.table.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeToContents)
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.itemSelectionChanged.connect(self._show)
        self.table.doubleClicked.connect(lambda _: self._download())
        self.lay.addWidget(self.table, 3)

        box, self.details = card()
        self.details.setSpacing(3)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(box)
        scroll.setMinimumHeight(170)
        self.lay.addWidget(scroll, 2)
        self.detail_widgets = []
        self.lay.addLayout(_buttons(self, "📥  Download", self._download))
        if rows:
            self.table.selectRow(0)

    def _show(self):
        for w in self.detail_widgets:
            w.setParent(None)
        self.detail_widgets = []
        sel = self.table.selectionModel().selectedRows()
        if not sel:
            return
        style = {"mail": ("fileName", ""), "file": ("noticeText", "padding-left: 22px;"), "note": ("hint", "")}
        for kind, text in self.rows[sel[0].row()]["details"]:
            name, extra = style.get(kind, ("noticeText", ""))
            w = label(text, name, wrap=True)
            if extra:
                w.setStyleSheet(extra)
            self.details.addWidget(w)
            self.detail_widgets.append(w)

    def _download(self):
        sel = self.table.selectionModel().selectedRows()
        if not sel:
            from PySide6.QtWidgets import QMessageBox
            QMessageBox.warning(self, "No Email Selected", "Select a job first.")
            return
        self.choice = sel[0].row()
        self.accept()

    def run(self):
        self.exec()
        return self.choice


class ProjectDialog(_Dialog):
    """'Which USO Project?' (tkinter pick_project): the closest USO places, with a search box."""

    def __init__(self, parent, res: dict, rows: list):
        super().__init__(parent, "Which USO Project?", width=960)
        self.setMinimumHeight(520)
        self.uso_rows, self.shown, self.choice = rows, [], None
        intro = ("The same area name is in more than one project - choose the right one:"
                 if res["status"] == "ambiguous" else
                 "The area was not found in the USO sheet. Choose the closest place, or search another spelling:")
        self.lay.addWidget(label(intro, "fieldLabel", wrap=True))
        name = label(res["job_name"], "cardTitle")
        name.setAlignment(Qt.AlignRight)
        self.lay.addWidget(name)
        bar = QHBoxLayout()
        self.query = QLineEdit(res["job_name"])
        self.query.setAlignment(Qt.AlignRight)
        self.query.setLayoutDirection(Qt.RightToLeft)
        self.query.returnPressed.connect(self._search)
        bar.addWidget(self.query, 1)
        b = QPushButton("🔍  Search")
        b.setObjectName("secondary")
        b.clicked.connect(self._search)
        bar.addWidget(b)
        self.lay.addLayout(bar)
        self.table = _table(["Match", "المشروع", "المحافظة", "القرية", "Sheet", "Site codes"])
        h = self.table.horizontalHeader()
        h.setSectionResizeMode(QHeaderView.ResizeToContents)
        h.setSectionResizeMode(3, QHeaderView.Stretch)
        self.table.doubleClicked.connect(lambda _: self._use())
        self.lay.addWidget(self.table, 1)
        self.lay.addLayout(_buttons(self, "✓  Use Selected", self._use, cancel_text="Skip",
                                    left=label("Your choice is remembered for this job name (learned_projects.json).",
                                               "hint")))
        self._fill(res["candidates"])

    def _fill(self, cands):
        self.shown = cands[:30]
        self.table.setRowCount(0)
        for c in self.shown:
            i = self.table.rowCount()
            self.table.insertRow(i)
            for col, text in enumerate((f"{c['score']:.0%}", c["project"], c["governorate"],
                                        c["village"].replace("\n", " "), c["sheet"], ", ".join(sorted(c["codes"])[:4]))):
                self.table.setItem(i, col, _cell(text, Qt.AlignCenter if col == 0 else Qt.AlignRight))
        if self.shown:
            self.table.selectRow(0)

    def _search(self):
        self._fill([c for c in core.uso_candidates(self.uso_rows, [self.query.text()]) if c["score"] > 0])

    def _use(self):
        sel = self.table.selectionModel().selectedRows()
        if sel:
            self.choice = self.shown[sel[0].row()]
            self.accept()

    def run(self):
        self.exec()
        return self.choice


class YearsDialog(_Dialog):
    """'Report Years Found' (tkinter offer_multi_year window): the plan, then Generate N year(s) / Cancel."""

    def __init__(self, parent, plan: dict, text: str, folder: str):
        super().__init__(parent, "Report Years Found", width=900)
        self.setMinimumHeight(560)
        n = len(plan["years"])
        head = label(f"{n} report year(s) can be made", "pageTitle")
        head.setStyleSheet("color: #0F5C7E;")
        self.lay.addWidget(head)
        self.lay.addWidget(label(f"from the files in:  {folder}", "hint", wrap=True))

        body = QWidget()
        bl = QVBoxLayout(body)
        bl.setContentsMargins(4, 4, 12, 4)
        bl.setSpacing(4)
        lines = [s.strip() for s in text.split("\n") if s.strip()]
        n_warn = sum(1 for s in lines if s.startswith("⚠"))
        warned = False
        for s in lines:
            if s.startswith("→"):
                bl.addSpacing(6)
                bl.addWidget(divider())
                w = label(s, "cardTitle")
                w.setStyleSheet("color: #0F7B3F; font-size: 16px;")
            elif s.startswith("•"):
                w = label(s, "noticeText", wrap=True)
                w.setStyleSheet("padding-left: 22px;")
            elif s.startswith("⚠"):
                if not warned:
                    bl.addSpacing(6)
                    bl.addWidget(divider())
                    t = label(f"⚠  Notes ({n_warn})", "cardTitle")
                    t.setStyleSheet("color: #B25900;")
                    bl.addWidget(t)
                    warned = True
                w = label(s, "noticeText", wrap=True)
                w.setStyleSheet("color: #B25900; padding-left: 10px;")
            elif s.startswith("✗"):
                bl.addWidget(divider())
                w = label(s, "cardTitle", wrap=True)
                w.setStyleSheet("color: #C00000;")
            else:
                w = label(s, "cardTitle", wrap=True)
                w.setStyleSheet("color: #0F5C7E; font-size: 13px;")
            bl.addWidget(w)
        bl.addSpacing(6)
        bl.addWidget(divider())
        foot = label("Each year is made from the one before it (reports + .kmz). "
                     "Screenshots are taken at the end, one year at a time.", "hint", wrap=True)
        foot.setStyleSheet("font-style: italic;")
        bl.addWidget(foot)
        bl.addStretch(1)
        frame, fl = card()
        fl.addWidget(body)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(frame)
        self.lay.addWidget(scroll, 1)
        self.lay.addLayout(_buttons(self, f"Generate {n} year(s)", self.accept))

    def run(self) -> bool:
        return self.exec() == _Dialog.Accepted
