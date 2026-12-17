"""
Look-only prototype of the new main window (Phase 1 of UI_REDESIGN_PLAN.md).

Sample data only: nothing here reads files or calls the report logic in main.py.

    .venv\\Scripts\\python.exe -m ui_qt.prototype              # open the window
    .venv\\Scripts\\python.exe -m ui_qt.prototype --shots DIR  # save one PNG per step into DIR and quit
"""
import os
import sys

from PySide6.QtCore import QTimer, Qt
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QFrame, QGridLayout, QHBoxLayout, QMainWindow, QProgressBar,
    QPushButton, QScrollArea, QStackedWidget, QVBoxLayout, QWidget,
)

from .theme import build_qss, ltr, ui_font_family
from .widgets import (
    MetricTile, SeverityCard, StepButton, ToggleSwitch, card, divider, label, page_shell, pill, segmented, shadow,
)


# ---------------------------------------------------------------- main window parts
STEPS = [  # (sidebar name, hint, status)
    ("Download", "Outlook job", "done"),
    ("Files", "Weekly · DT · template", "done"),
    ("Sheets", "Weekly + DT sheets", "done"),
    ("Metrics", "1 check failed", "check"),
    ("Google Earth Map", "Export + screenshot", "pending"),
    ("Generate", "KPI + final report", "pending"),
    ("Reply", "Outlook Reply-All", "pending"),
]


def build_sidebar(on_select) -> tuple[QWidget, list[StepButton]]:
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
    group = QButtonGroup(side)
    buttons = []
    for i, (name, hint, status) in enumerate(STEPS):
        btn = StepButton(name, hint, status)
        group.addButton(btn, i)
        lay.addWidget(btn)
        buttons.append(btn)
    group.idClicked.connect(on_select)
    lay.addStretch(1)
    last = QPushButton("Show Last Summary")
    last.setObjectName("secondary")
    lay.addWidget(last)
    return side, buttons


def build_header() -> QWidget:
    head = QFrame()
    head.setObjectName("header")
    head.setFixedHeight(128)
    shadow(head, blur=28, dy=6, alpha=55)
    lay = QHBoxLayout(head)
    lay.setContentsMargins(26, 18, 18, 18)
    left = QVBoxLayout()
    left.setSpacing(6)
    left.addStretch(1)
    left.addWidget(label("JOB", "yearCaption"))
    left.addWidget(label("ابو لهو الجنوبى", "jobName"))
    chips = QHBoxLayout()
    chips.setSpacing(8)
    for text in ("USO Project:  المرحلة الثالثة", "Site 4127", "2G + 4G"):
        c = label(text, "chip")
        chips.addWidget(c)
    chips.addStretch(1)
    left.addLayout(chips)
    left.addStretch(1)
    lay.addLayout(left, 1)

    badge = QFrame()
    badge.setObjectName("yearBadge")
    badge.setMinimumWidth(300)
    b = QVBoxLayout(badge)
    b.setContentsMargins(22, 12, 22, 12)
    b.setSpacing(2)
    cap = label("REPORT YEAR", "yearCaption")
    name = label("السنة الأولى", "yearName")
    dates = label("29/4/2025  →  28/4/2026", "yearDates")
    for w in (cap, name, dates):
        w.setAlignment(Qt.AlignCenter)
        b.addWidget(w)
    lay.addWidget(badge)
    return head

def file_row(icon: str, icon_color: str, kind_label: str, name: str, folder: str, status: tuple[str, str]) -> QWidget:
    row = QWidget()
    lay = QHBoxLayout(row)
    lay.setContentsMargins(0, 2, 0, 2)
    lay.setSpacing(14)
    ic = label(icon, "fileIcon")
    ic.setFixedSize(40, 40)
    ic.setAlignment(Qt.AlignCenter)
    tint = QColor(icon_color)
    ic.setStyleSheet(f"background: rgba({tint.red()},{tint.green()},{tint.blue()},0.12); color: {icon_color};")
    lay.addWidget(ic)
    col = QVBoxLayout()
    col.setSpacing(1)
    col.addWidget(label(kind_label, "fieldLabel"))
    col.addWidget(label(name, "fileName"))
    col.addWidget(label(folder, "filePath"))
    lay.addLayout(col, 1)
    lay.addWidget(pill(*status), 0, Qt.AlignVCenter)
    btn = QPushButton("Change…")
    btn.setObjectName("secondary")
    lay.addWidget(btn, 0, Qt.AlignVCenter)
    return row

def build_files_page() -> QWidget:
    page, lay = page_shell("Files", "Input files for this job. Everything below was found in the job folder.")
    folder = r"…\Jobs\2026\ابو لهو الجنوبى"

    files, fl = card("Input files", "Weekly OSS export, drive test export and the Word template.")
    fl.addWidget(file_row("XLS", "#1E7B34", "Weekly OSS data", "Weekly KPIs ابو لهو الجنوبى.xlsx", folder, ("✓ Found", "ok")))
    fl.addWidget(divider())
    fl.addWidget(file_row("DT", "#B25900", "Drive test", "DT ابو لهو الجنوبى 2026-03-12.xlsx", folder, ("✓ Found", "ok")))
    fl.addWidget(divider())
    fl.addWidget(file_row("DOC", "#1F6FD1", "Word template", "KPI Template 2G-4G.docx", r"…\Templates", ("✓ Found", "ok")))
    lay.addWidget(files)

    prev, pl = card("Last year's reports", "Used to carry the go-live date and the year forward.")
    pl.addWidget(SeverityCard("ok", "«تقرير ابو لهو الجنوبى (انشاء)_EDITED.docx»", title="Previous KPI report"))
    pl.addWidget(SeverityCard("ok", "«تقرير نهائي ابو لهو الجنوبى (السنة الأولى)_EDITED.docx»",
                              title="Final report (نهائى)"))
    pl.addWidget(SeverityCard("caution", "Final report period 29/4/2025 → 28/4/2026; weekly OSS data starts "
                                         "1/5/2025 (2 days later). Worth a look, not a blocker.",
                              title="Period check"))
    lay.addWidget(prev)

    out, ol = card("Output", "What to make and which year folder to save it in.")
    grid = QGridLayout()
    grid.setHorizontalSpacing(24)
    grid.setVerticalSpacing(14)
    grid.setColumnStretch(1, 1)
    grid.addWidget(label("Output year", "fieldLabel"), 0, 0)
    combo = QComboBox()
    combo.addItems([ltr("السنة الثانية  ·  Edited - السنة الثانية"), ltr("السنة الأولى  ·  Edited - السنة الأولى")])
    combo.setMinimumWidth(340)
    grid.addWidget(combo, 0, 1, Qt.AlignLeft)
    grid.addWidget(label("Report type", "fieldLabel"), 1, 0)
    grid.addWidget(segmented(["KPI report", "KPI + Final (نهائى)", "Final only"], 1), 1, 1, Qt.AlignLeft)
    grid.addWidget(label("No drive test", "fieldLabel"), 2, 0)
    nodt = QHBoxLayout()
    nodt.setSpacing(10)
    nodt.addWidget(ToggleSwitch(False))
    nodt.addWidget(label("This job has no DT data (weekly KPIs only)", "cardSub"))
    nodt.addStretch(1)
    grid.addLayout(nodt, 2, 1)
    ol.addLayout(grid)
    lay.addWidget(out)
    lay.addStretch(1)
    return page


METRICS = [  # name, value, unit, limit, passed, tech
    ("Call drop rate", "0.00", "%", "≤ 2%", True, "2G"),
    ("Call setup success", "99.12", "%", "≥ 98%", True, "2G"),
    ("RxLev ≥ -85 dBm", "93.4", "%", "≥ 95%", False, "2G"),
    ("RxQual 0–4", "97.8", "%", "≥ 95%", True, "2G"),
    ("DL throughput", "25.54", "Mbps", "≥ 7 Mbps", True, "4G"),
    ("UL throughput", "6.81", "Mbps", "≥ 2 Mbps", True, "4G"),
    ("RSRP ≥ -105 dBm", "98.6", "%", "≥ 95%", True, "4G"),
    ("Availability", "99.97", "%", "≥ 99.9%", True, "OSS"),
]


def build_metrics_page() -> QWidget:
    page, lay = page_shell("Metrics", "Drive test and weekly OSS values against the contract thresholds.")
    summary = QHBoxLayout()
    summary.setSpacing(10)
    summary.addWidget(pill("7 passed", "ok"))
    summary.addWidget(pill("1 failed", "warn"))
    summary.addWidget(pill("DT 12/3/2026 · 214 calls", "info"))
    summary.addStretch(1)
    more = QPushButton("Open full metrics…")
    more.setObjectName("ghost")
    summary.addWidget(more)
    lay.addLayout(summary)
    grid = QGridLayout()
    grid.setSpacing(14)
    for i, m in enumerate(METRICS):
        grid.addWidget(MetricTile(*m), i // 4, i % 4)
    lay.addLayout(grid)
    lay.addWidget(SeverityCard("warn", "2G RxLev ≥ -85 dBm is 93.4%, below the 95% limit. "
                                       "Check the 2G drive-test points on the Google Earth map before sending.",
                               title="1 threshold not met"))
    lay.addStretch(1)
    return page


RESULTS = [  # (kind, title, text)
    ("ok", "KPI report saved", "«تقرير ابو لهو الجنوبى (السنة الثانية)_EDITED.docx»"),
    ("ok", "Final report saved", "«تقرير نهائي ابو لهو الجنوبى (السنة الثانية)_EDITED.docx»"),
    ("info", "Year ordinal changed in the text (4 places)", "«السنة الأولى» → «السنة الثانية»"),
    ("caution", "Drive test dates 1 day apart", "2G drive test 12/3/2026, 4G drive test 13/3/2026."),
    ("warn", "Period mismatch", "Final report period 29/4/2025 → 28/4/2026 but weekly OSS data ends 20/4/2026 "
                                "(8 days short)."),
    ("problem", "🚩 RED FLAG", "Call events logged twice in the DT file (214 → 428). Counts were halved: check "
                              "the drive test export before sending."),
    ("note", "", "Saved in «Edited - السنة الثانية» next to the job folder."),
]


def build_generate_page() -> QWidget:
    page, lay = page_shell("Generate", "Make the reports, then review the results below.")
    actions = QHBoxLayout()
    actions.setSpacing(10)
    gen = QPushButton("Generate reports")
    gen.setObjectName("primary")
    shadow(gen, blur=18, dy=4, alpha=60)
    actions.addWidget(gen)
    only = QPushButton("Generate نهائى only")
    only.setObjectName("secondary")
    actions.addWidget(only)
    actions.addStretch(1)
    lay.addLayout(actions)

    res, rl = card("Report Complete", "السنة الثانية · 2 files made · 1 problem, 1 warning to check")
    head = rl.itemAt(0).layout()
    head.addSpacing(6)
    state = QHBoxLayout()
    state.addWidget(pill("1 problem", "warn"))
    state.addWidget(pill("1 warning", "check"))
    state.addWidget(pill("2 saved", "ok"))
    state.addStretch(1)
    head.addLayout(state)
    rl.setSpacing(8)
    for kind, title, text in RESULTS:
        rl.addWidget(SeverityCard(kind, text, title=title))
    lay.addWidget(res)
    lay.addStretch(1)
    return page


def build_simple_page(title: str, subtitle: str, rows: list[tuple[str, str, str]]) -> QWidget:
    page, lay = page_shell(title, subtitle)
    c, cl = card(title)
    for kind, t, text in rows:
        cl.addWidget(SeverityCard(kind, text, title=t))
    lay.addWidget(c)
    lay.addStretch(1)
    return page


def build_progress() -> QWidget:
    box = QFrame()
    box.setObjectName("progressCard")
    shadow(box, blur=18, dy=2, alpha=18)
    lay = QVBoxLayout(box)
    lay.setContentsMargins(18, 12, 18, 14)
    lay.setSpacing(8)
    top = QHBoxLayout()
    top.addWidget(label("Generating KPI report…", "progressText"))
    top.addWidget(label("Step 3 of 6 · Weekly charts (2G availability)", "progressSub"))
    top.addStretch(1)
    pct = label("62%", "progressPct")
    top.addWidget(pct)
    cancel = QPushButton("Cancel")
    cancel.setObjectName("ghost")
    top.addWidget(cancel)
    lay.addLayout(top)
    bar = QProgressBar()
    bar.setTextVisible(False)
    bar.setRange(0, 1000)
    bar.setValue(620)
    lay.addWidget(bar)
    box.bar, box.pct = bar, pct
    return box


class PrototypeWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Telecom Performance Report Generator")
        self.resize(1320, 860)
        root = QWidget()
        root.setObjectName("page")
        self.setCentralWidget(root)
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        self.stack = QStackedWidget()
        sidebar, self.steps = build_sidebar(self.stack.setCurrentIndex)
        outer.addWidget(sidebar)

        main = QVBoxLayout()
        main.setContentsMargins(24, 20, 24, 18)
        main.setSpacing(18)
        main.addWidget(build_header())
        main.addWidget(self.stack, 1)
        self.progress = build_progress()
        main.addWidget(self.progress)
        outer.addLayout(main, 1)

        self.stack.addWidget(build_simple_page("Download", "Jobs found in Outlook.", [
            ("ok", "Downloaded", "«ابو لهو الجنوبى» · 3 attachments saved to the job folder"),
            ("info", "Job folder named after its USO project", "«ابو لهو الجنوبى (المرحلة الثالثة)»"),
        ]))
        self.stack.addWidget(build_files_page())
        self.stack.addWidget(build_simple_page("Sheets", "Which sheet holds the data.", [
            ("ok", "Weekly sheet", "«KPIs اسبوعى»"), ("ok", "DT sheet", "«Call Events»"),
        ]))
        self.stack.addWidget(build_metrics_page())
        self.stack.addWidget(build_simple_page("Google Earth Map", "Map export and screenshot.", [
            ("note", "Not done yet", "Export the drive-test points to «ابو لهو الجنوبى السنة الثانية.kmz»."),
        ]))
        self.stack.addWidget(build_generate_page())
        self.stack.addWidget(build_simple_page("Reply", "Outlook Reply-All with the reports attached.", [
            ("info", "To / CC", "Only @tra.gov.eg addresses are kept."),
        ]))
        self.select(1)

        # sample animation so the bar looks alive in the live window
        self._tick = QTimer(self)
        self._tick.timeout.connect(self._advance)
        self._tick.start(40)

    def select(self, index: int):
        self.steps[index].setChecked(True)
        self.stack.setCurrentIndex(index)

    def _advance(self):
        bar = self.progress.bar
        value = bar.value() + 3
        if value > 1000:
            value = 0
        bar.setValue(value)
        self.progress.pct.setText(f"{value // 10}%")


def main():
    shots = None
    if "--shots" in sys.argv:
        shots = sys.argv[sys.argv.index("--shots") + 1]
        os.makedirs(shots, exist_ok=True)
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    family = ui_font_family()
    app.setFont(QFont(family, 10))
    app.setStyleSheet(build_qss(family))
    win = PrototypeWindow()
    win.show()
    if shots:
        win._tick.stop()
        pages = {1: "files", 3: "metrics", 5: "generate", 0: "download"}

        def capture():
            for idx, name in pages.items():
                win.select(idx)
                app.processEvents()
                win.grab().save(os.path.join(shots, f"{idx}_{name}.png"))
                inner = win.stack.currentWidget().findChild(QScrollArea).widget()  # whole page, past the fold
                inner.grab(inner.rect().adjusted(0, 0, 0, inner.sizeHint().height() - inner.height())) \
                    .save(os.path.join(shots, f"{idx}_{name}_full.png"))
            print("font:", family, "dpr:", win.devicePixelRatioF())
            app.quit()

        QTimer.singleShot(600, capture)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
