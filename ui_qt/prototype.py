"""
Look-only prototype of the new main window (Phase 1 of UI_REDESIGN_PLAN.md).

Sample data only: nothing here reads files or calls the report logic in main.py.

    .venv\\Scripts\\python.exe -m ui_qt.prototype              # open the window
    .venv\\Scripts\\python.exe -m ui_qt.prototype --shots DIR  # save one PNG per step into DIR and quit
"""
import os
import re
import sys

from PySide6.QtCore import QEasingCurve, QPropertyAnimation, QRectF, QSize, Qt, QTimer, Property
from PySide6.QtGui import QColor, QFont, QFontDatabase, QPainter, QPainterPath
from PySide6.QtWidgets import (
    QAbstractButton, QApplication, QButtonGroup, QComboBox, QFrame, QGraphicsDropShadowEffect, QGridLayout,
    QHBoxLayout, QLabel, QMainWindow, QProgressBar, QPushButton, QScrollArea, QSizePolicy, QStackedWidget,
    QVBoxLayout, QWidget,
)

# ---------------------------------------------------------------- colours (rules kept from main.py)
PRIMARY = "#0F5C7E"
INK = "#1A2B34"
MUTED = "#6B7A85"
LINE = "#E2E8ED"
PAGE_BG = "#F4F7F9"

# kind -> (strip / text colour, card background, glyph). Same colours as _RESULT_STYLES in main.py.
SEVERITY = {
    "ok":      ("#1E7B34", "#FFFFFF", "✓"),
    "info":    (PRIMARY, "#FFFFFF", "i"),
    "note":    ("#6B6B6B", "#FFFFFF", "i"),
    "check":   ("#B25900", "#FFFFFF", "!"),
    "caution": ("#7A5C00", "#FFF6CC", "!"),
    "warn":    ("#C62828", "#FDECEA", "!"),
    "problem": ("#FFFFFF", "#C62828", "✕"),
}

# Bidi: Qt follows the Unicode bidi rules like tkinter, so «old» → «new» between two Arabic quotes still comes out
# reversed, a number next to Arabic jumps across it, and a line that starts with Arabic becomes a right-aligned RTL
# paragraph. Fix (Unicode isolates, which Qt supports): a left-to-right mark at the start (LTR paragraph, aligned
# like the rest of the English UI), each «...» quote in a left-to-right isolate (so 'name (السنة الثانية)_EDITED.docx'
# keeps its suffix on the right) and each Arabic run in a right-to-left isolate (so nothing around it is pulled in).
LRM, LRI, RLI, PDI = "\u200e", "\u2066", "\u2067", "\u2069"
_ARABIC_RUN = re.compile(r"\(?[\u0600-\u06ff](?:[\u0600-\u06ff\s()]*[\u0600-\u06ff])?\)?")


def _isolate_run(m: re.Match) -> str:
    """One Arabic run in a right-to-left isolate; an outer bracket only goes in with its partner."""
    run, before, after = m.group(0), "", ""
    if run.startswith("(") and run.count("(") > run.count(")"):
        before, run = "(", run[1:]
    if run.endswith(")") and run.count(")") > run.count("("):
        run, after = run[:-1], ")"
    return before + RLI + run + PDI + after


def ltr(text: str) -> str:
    """Text for an English (left-to-right) line that may hold Arabic names or «old» → «new» quotes."""
    if not _ARABIC_RUN.search(text):
        return text
    text = _ARABIC_RUN.sub(_isolate_run, text)
    return LRM + text.replace("«", LRI + "«").replace("»", "»" + PDI)


def ui_font_family() -> str:
    families = set(QFontDatabase.families())
    for name in ("Segoe UI Variable Text", "Segoe UI Variable", "Segoe UI"):
        if name in families:
            return name
    return QApplication.font().family()


# ---------------------------------------------------------------- style sheet
ICONS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icons").replace("\\", "/")


def build_qss(font: str) -> str:
    return f"""
* {{ font-family: "{font}", "Segoe UI"; color: {INK}; }}
QMainWindow, #page {{ background: {PAGE_BG}; }}
QScrollArea, QScrollArea > QWidget > QWidget {{ background: transparent; border: none; }}

/* sidebar */
#sidebar {{ background: #FFFFFF; border-right: 1px solid {LINE}; }}
#appName {{ font-size: 15px; font-weight: 700; color: {PRIMARY}; }}
#appSub {{ font-size: 11px; color: {MUTED}; }}
#sideSection {{ font-size: 10px; font-weight: 700; color: #8A98A3; letter-spacing: 1px; }}
StepButton {{ background: transparent; border: none; border-radius: 10px; text-align: left; }}
StepButton:hover {{ background: #F0F4F7; }}
StepButton:checked {{ background: #E4EFF5; }}
#stepName {{ font-size: 13px; font-weight: 600; }}
#stepHint {{ font-size: 11px; color: {MUTED}; }}

/* slim scroll bars */
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #C9D3DA; border-radius: 3px; min-height: 40px; margin: 0 2px; }}
QScrollBar::handle:vertical:hover {{ background: #9FB0BC; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}

/* header */
#header {{ border-radius: 14px;
          background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #0B4A66, stop:0.55 #0F5C7E, stop:1 #1F6FD1); }}
#header QLabel {{ color: #FFFFFF; background: transparent; }}
#jobName {{ font-size: 22px; font-weight: 700; }}
#jobMeta {{ font-size: 12px; color: rgba(255,255,255,0.80); }}
#chip {{ background: rgba(255,255,255,0.16); border: 1px solid rgba(255,255,255,0.28);
         border-radius: 11px; padding: 3px 10px; font-size: 11px; font-weight: 600; }}
#yearBadge {{ background: rgba(255,255,255,0.14); border: 1px solid rgba(255,255,255,0.35);
              border-radius: 14px; }}
#yearCaption {{ font-size: 10px; font-weight: 700; letter-spacing: 1px; color: rgba(255,255,255,0.75); }}
#yearName {{ font-size: 26px; font-weight: 700; }}
#yearDates {{ font-size: 13px; font-weight: 600; color: rgba(255,255,255,0.92); }}

/* page titles + cards */
#pageTitle {{ font-size: 20px; font-weight: 700; }}
#pageSub {{ font-size: 12px; color: {MUTED}; }}
#card {{ background: #FFFFFF; border: 1px solid {LINE}; border-radius: 12px; }}
#cardTitle {{ font-size: 14px; font-weight: 700; }}
#cardSub {{ font-size: 11px; color: {MUTED}; }}
#fieldLabel {{ font-size: 12px; font-weight: 600; color: #42525C; }}
#fileName {{ font-size: 13px; font-weight: 600; }}
#filePath {{ font-size: 11px; color: {MUTED}; }}
#fileIcon {{ border-radius: 10px; font-size: 12px; font-weight: 700; }}
#divider {{ background: {LINE}; max-height: 1px; min-height: 1px; border: none; }}

/* status pills */
#pill {{ border-radius: 10px; padding: 2px 9px; font-size: 11px; font-weight: 700; }}
#pill[kind="ok"] {{ color: #1E7B34; background: #E4F3E8; }}
#pill[kind="warn"] {{ color: #C62828; background: #FDECEA; }}
#pill[kind="check"] {{ color: #B25900; background: #FFF0DE; }}
#pill[kind="info"] {{ color: {PRIMARY}; background: #E4EFF5; }}

/* buttons */
QPushButton#primary {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0F5C7E, stop:1 #1768B0);
                      color: #FFFFFF; border: none; border-radius: 10px; padding: 10px 22px;
                      font-size: 13px; font-weight: 700; }}
QPushButton#primary:hover {{ background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #127097, stop:1 #1B78C9); }}
QPushButton#secondary {{ background: #FFFFFF; color: {PRIMARY}; border: 1px solid #C9D6DE; border-radius: 9px;
                        padding: 7px 14px; font-size: 12px; font-weight: 600; }}
QPushButton#secondary:hover {{ background: #F0F6F9; border-color: {PRIMARY}; }}
QPushButton#ghost {{ background: transparent; color: {PRIMARY}; border: none; padding: 6px 8px;
                    font-size: 12px; font-weight: 600; }}
QPushButton#ghost:hover {{ background: #EAF2F6; border-radius: 8px; }}

/* segmented control */
#segment {{ background: #EEF2F5; border-radius: 10px; }}
#segment QPushButton {{ background: transparent; border: none; border-radius: 8px; padding: 7px 14px;
                        font-size: 12px; font-weight: 600; color: #52626C; }}
#segment QPushButton:checked {{ background: #FFFFFF; color: {PRIMARY}; }}

QComboBox {{ background: #FFFFFF; border: 1px solid #C9D6DE; border-radius: 9px; padding: 6px 12px;
            font-size: 13px; min-height: 22px; }}
QComboBox:hover {{ border-color: {PRIMARY}; }}
QComboBox::drop-down {{ border: none; width: 30px; }}
QComboBox::down-arrow {{ image: url("{ICONS}/chevron-down.svg"); width: 12px; height: 12px; }}
QComboBox QAbstractItemView {{ border: 1px solid {LINE}; selection-background-color: #E4EFF5;
                              selection-color: {INK}; outline: none; }}

/* notices (Files step) and result cards */
#notice {{ border-radius: 10px; }}
#noticeText {{ font-size: 12px; }}
#noticeTitle {{ font-size: 12px; font-weight: 700; }}
#sevGlyph {{ border-radius: 11px; font-size: 12px; font-weight: 800; }}

/* metric tiles */
#tile {{ background: #FFFFFF; border: 1px solid {LINE}; border-radius: 12px; }}
#tileName {{ font-size: 12px; font-weight: 600; color: #42525C; }}
#tileValue {{ font-size: 28px; font-weight: 700; }}
#tileUnit {{ font-size: 13px; font-weight: 600; color: {MUTED}; }}
#tileLimit {{ font-size: 11px; color: {MUTED}; }}

/* progress */
#progressCard {{ background: #FFFFFF; border: 1px solid {LINE}; border-radius: 12px; }}
#progressText {{ font-size: 12px; font-weight: 600; }}
#progressSub {{ font-size: 11px; color: {MUTED}; }}
#progressPct {{ font-size: 12px; font-weight: 700; color: {PRIMARY}; }}
QProgressBar {{ background: #E6EDF1; border: none; border-radius: 3px; max-height: 6px; min-height: 6px; }}
QProgressBar::chunk {{ border-radius: 3px;
                      background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0F5C7E, stop:1 #2E8BE0); }}
"""


# ---------------------------------------------------------------- small helpers
def shadow(widget: QWidget, blur: int = 22, dy: int = 3, alpha: int = 22) -> QWidget:
    effect = QGraphicsDropShadowEffect(widget)
    effect.setBlurRadius(blur)
    effect.setOffset(0, dy)
    effect.setColor(QColor(15, 45, 65, alpha))
    widget.setGraphicsEffect(effect)
    return widget


def label(text: str, name: str = "", wrap: bool = False) -> QLabel:
    lab = QLabel(ltr(text))
    if name:
        lab.setObjectName(name)
    lab.setWordWrap(wrap)
    return lab


def pill(text: str, kind: str) -> QLabel:
    lab = label(text, "pill")
    lab.setProperty("kind", kind)
    lab.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
    return lab


def card(title: str = "", subtitle: str = "") -> tuple[QFrame, QVBoxLayout]:
    frame = QFrame()
    frame.setObjectName("card")
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(20, 18, 20, 18)
    lay.setSpacing(12)
    if title:
        head = QVBoxLayout()
        head.setSpacing(2)
        head.addWidget(label(title, "cardTitle"))
        if subtitle:
            head.addWidget(label(subtitle, "cardSub", wrap=True))
        lay.addLayout(head)
    shadow(frame)
    return frame, lay


def divider() -> QFrame:
    line = QFrame()
    line.setObjectName("divider")
    return line


def glyph(kind: str, size: int = 22) -> QLabel:
    color, bg, char = SEVERITY[kind]
    lab = label(char, "sevGlyph")
    lab.setFixedSize(size, size)
    lab.setAlignment(Qt.AlignCenter)
    if kind == "problem":
        lab.setStyleSheet("background: #FFFFFF; color: #C62828;")
    else:
        lab.setStyleSheet(f"background: {color}; color: #FFFFFF;")
    return lab


# ---------------------------------------------------------------- custom widgets
class ToggleSwitch(QAbstractButton):
    """A rounded on/off switch (replaces a plain tick box)."""

    def __init__(self, checked: bool = False, parent=None):
        super().__init__(parent)
        self.setCheckable(True)
        self.setChecked(checked)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedSize(40, 22)
        self._pos = 1.0 if checked else 0.0
        self._anim = QPropertyAnimation(self, b"knob", self)
        self._anim.setDuration(140)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)
        self.toggled.connect(self._slide)

    def _slide(self, on: bool):
        self._anim.stop()
        self._anim.setEndValue(1.0 if on else 0.0)
        self._anim.start()

    def get_knob(self) -> float:
        return self._pos

    def set_knob(self, value: float):
        self._pos = value
        self.update()

    knob = Property(float, get_knob, set_knob)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        off, on = QColor("#C5D0D7"), QColor(PRIMARY)
        track = QColor(int(off.red() + (on.red() - off.red()) * self._pos),
                       int(off.green() + (on.green() - off.green()) * self._pos),
                       int(off.blue() + (on.blue() - off.blue()) * self._pos))
        p.setPen(Qt.NoPen)
        p.setBrush(track)
        p.drawRoundedRect(QRectF(0, 0, 40, 22), 11, 11)
        p.setBrush(QColor("#FFFFFF"))
        p.drawEllipse(QRectF(3 + 18 * self._pos, 3, 16, 16))


class StepButton(QPushButton):
    """One sidebar step: number, name, hint and a status badge (✓ done / ! check / • pending)."""

    STATUS = {"done": ("✓", "#1E7B34", "#E4F3E8"), "check": ("!", "#B25900", "#FFF0DE"),
              "pending": ("•", "#8A98A3", "#EEF2F5"), "current": ("•", "#FFFFFF", PRIMARY)}

    def __init__(self, name: str, hint: str, status: str):
        super().__init__()
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(54)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 8)
        lay.setSpacing(12)
        char, fg, bg = self.STATUS[status]
        badge = label(char)
        badge.setFixedSize(26, 26)
        badge.setAlignment(Qt.AlignCenter)
        badge.setStyleSheet(f"background: {bg}; color: {fg}; border-radius: 13px; font-size: 13px; font-weight: 800;")
        text = QVBoxLayout()
        text.setSpacing(0)
        text.addWidget(label(name, "stepName"))
        text.addWidget(label(hint, "stepHint"))
        lay.addWidget(badge)
        lay.addLayout(text, 1)
        for child in self.findChildren(QLabel):
            child.setAttribute(Qt.WA_TransparentForMouseEvents)


class SeverityCard(QFrame):
    """A result / notice line as a card with a coloured strip on the left (painted, so it follows the radius)."""

    def __init__(self, kind: str, text: str, title: str = "", radius: int = 10):
        super().__init__()
        self.kind, self.radius = kind, radius
        color, bg, _ = SEVERITY[kind]
        self._strip = QColor("#8E1B1B" if kind == "problem" else color)
        self._bg = QColor(bg)
        self._border = QColor("#C62828" if kind == "problem" else (LINE if bg == "#FFFFFF" else color))
        if bg != "#FFFFFF" and kind != "problem":
            self._border.setAlpha(70)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(18, 11, 14, 11)
        lay.setSpacing(12)
        lay.addWidget(glyph(kind), 0, Qt.AlignTop)
        col = QVBoxLayout()
        col.setSpacing(2)
        fg = "#FFFFFF" if kind == "problem" else (INK if kind in ("ok", "info", "note") else color)
        if title:
            t = label(title, "noticeTitle")
            t.setStyleSheet(f"color: {fg if kind != 'ok' else color};")
            col.addWidget(t)
        body = label(text, "noticeText", wrap=True)
        weight = "600" if kind in ("warn", "problem") else "400"
        body.setStyleSheet(f"color: {fg}; font-weight: {weight};"
                           + (f"color: {MUTED};" if kind == "note" else ""))
        body.setTextInteractionFlags(Qt.TextSelectableByMouse)
        col.addWidget(body)
        lay.addLayout(col, 1)

    def paintEvent(self, _event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        path = QPainterPath()
        path.addRoundedRect(r, self.radius, self.radius)
        p.fillPath(path, self._bg)
        p.save()
        p.setClipPath(path)
        p.fillRect(QRectF(r.left(), r.top(), 4, r.height()), self._strip)
        p.restore()
        p.setPen(self._border)
        p.drawPath(path)


class MetricTile(QFrame):
    """Threshold check as a tile: name, big value, limit underneath, pass / fail pill."""

    def __init__(self, name: str, value: str, unit: str, limit: str, passed: bool, tech: str):
        super().__init__()
        self.setObjectName("tile")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(6)
        top = QHBoxLayout()
        top.addWidget(label(name, "tileName"))
        top.addStretch(1)
        top.addWidget(pill(tech, "info"))
        lay.addLayout(top)
        row = QHBoxLayout()
        row.setSpacing(5)
        v = label(value, "tileValue")
        v.setStyleSheet(f"color: {'#1E7B34' if passed else '#C62828'};")
        row.addWidget(v, 0, Qt.AlignBottom)
        row.addWidget(label(unit, "tileUnit"), 0, Qt.AlignBottom)
        row.addStretch(1)
        lay.addLayout(row)
        bottom = QHBoxLayout()
        bottom.addWidget(label(f"Limit {limit}", "tileLimit"))
        bottom.addStretch(1)
        bottom.addWidget(pill("✓ Pass" if passed else "✕ Fail", "ok" if passed else "warn"))
        lay.addLayout(bottom)
        if not passed:
            self.setStyleSheet("#tile { border: 1px solid #F1B5B0; background: #FFFAF9; }")
        shadow(self, blur=18, dy=2, alpha=18)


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


def page_shell(title: str, subtitle: str) -> tuple[QWidget, QVBoxLayout]:
    page = QWidget()
    page.setObjectName("page")
    outer = QVBoxLayout(page)
    outer.setContentsMargins(0, 0, 0, 0)
    scroll = QScrollArea()
    scroll.setWidgetResizable(True)
    scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    inner = QWidget()
    lay = QVBoxLayout(inner)
    lay.setContentsMargins(4, 4, 8, 12)  # room for the card shadows
    lay.setSpacing(16)
    head = QVBoxLayout()
    head.setSpacing(2)
    head.addWidget(label(title, "pageTitle"))
    head.addWidget(label(subtitle, "pageSub"))
    lay.addLayout(head)
    scroll.setWidget(inner)
    outer.addWidget(scroll)
    return page, lay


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


def segmented(options: list[str], current: int) -> QWidget:
    seg = QFrame()
    seg.setObjectName("segment")
    lay = QHBoxLayout(seg)
    lay.setContentsMargins(3, 3, 3, 3)
    lay.setSpacing(2)
    group = QButtonGroup(seg)
    for i, text in enumerate(options):
        b = QPushButton(text)
        b.setCheckable(True)
        b.setChecked(i == current)
        b.setCursor(Qt.PointingHandCursor)
        group.addButton(b)
        lay.addWidget(b)
    seg.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Fixed)
    return seg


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
