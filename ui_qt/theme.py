"""Colours, style sheet, fonts and the bidi helper shared by every Qt screen."""
import os
import re

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QFontDatabase, QPalette
from PySide6.QtWidgets import QApplication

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
_AR = "\u0600-\u06ff\u0750-\u077f\u08a0-\u08ff\ufb50-\ufdff\ufe70-\ufeff"
# An Arabic name: starts with Arabic (or an opening bracket), may hold spaces, digits, brackets and dashes, and ends
# with Arabic or a closing bracket - 'ابو لهو الجنوبى [اسبقية 4]' is one run, '...(السنة الأولى)_EDITED' stops at ')'.
_ARABIC_RUN = re.compile(rf"[(\[]?[{_AR}](?:[{_AR}\s\d()\[\]\-–_]*[{_AR})\]])?")
_PAIRS = {"(": ")", "[": "]"}


def _isolate_run(m: re.Match) -> str:
    """One Arabic run in a right-to-left isolate; an outer bracket only goes in with its partner."""
    run, before, after = m.group(0), "", ""
    if run[0] in _PAIRS and run.count(run[0]) > run.count(_PAIRS[run[0]]):
        before, run = run[0], run[1:]
    for opening, closing in _PAIRS.items():
        if run.endswith(closing) and run.count(closing) > run.count(opening):
            run, after = run[:-1], closing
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


def light_palette() -> QPalette:
    """The app's colours for Qt's own widgets and dialogs (message boxes, file pickers) - always light."""
    p = QPalette()
    for role, color in ((QPalette.Window, PAGE_BG), (QPalette.WindowText, INK), (QPalette.Base, "#FFFFFF"),
                        (QPalette.AlternateBase, "#F4F7F9"), (QPalette.Text, INK), (QPalette.Button, "#FFFFFF"),
                        (QPalette.ButtonText, INK), (QPalette.ToolTipBase, "#FFFFFF"), (QPalette.ToolTipText, INK),
                        (QPalette.PlaceholderText, "#8A98A3"), (QPalette.Highlight, "#CFE3EE"),
                        (QPalette.HighlightedText, INK), (QPalette.Link, PRIMARY), (QPalette.BrightText, "#FFFFFF"),
                        (QPalette.Light, "#FFFFFF"), (QPalette.Midlight, "#EEF2F5"), (QPalette.Mid, "#C9D6DE"),
                        (QPalette.Dark, "#9FB0BC"), (QPalette.Shadow, "#6B7A85")):
        p.setColor(role, QColor(color))
    for role, color in ((QPalette.WindowText, "#8A98A3"), (QPalette.Text, "#8A98A3"),
                        (QPalette.ButtonText, "#8A98A3")):
        p.setColor(QPalette.Disabled, role, QColor(color))
    return p


def apply_theme(app: QApplication) -> str:
    """
    The look on the whole app: light even when Windows is in dark mode (Qt would otherwise draw its own dialogs
    dark, under our dark text), Fusion style, the UI font and the style sheet. Returns the font family.
    """
    hints = app.styleHints()
    if hasattr(hints, "setColorScheme"):  # Qt 6.8+
        hints.setColorScheme(Qt.ColorScheme.Light)
    app.setStyle("Fusion")
    app.setPalette(light_palette())
    family = ui_font_family()
    app.setFont(QFont(family, 10))
    app.setStyleSheet(build_qss(family))
    return family


# ---------------------------------------------------------------- style sheet
ICONS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icons").replace("\\", "/")


def build_qss(font: str) -> str:
    return f"""
* {{ font-family: "{font}", "Segoe UI"; color: {INK}; }}
QMainWindow, #page {{ background: {PAGE_BG}; }}
QMessageBox, QFileDialog, QColorDialog, QInputDialog {{ background: #FFFFFF; }}
QMessageBox QLabel {{ color: {INK}; font-size: 13px; }}
QMessageBox QPushButton, QFileDialog QPushButton, QColorDialog QPushButton {{
    background: #FFFFFF; color: {PRIMARY}; border: 1px solid #C9D6DE; border-radius: 8px; padding: 6px 18px;
    min-width: 64px; font-weight: 600; }}
QMessageBox QPushButton:hover, QFileDialog QPushButton:hover, QColorDialog QPushButton:hover {{
    background: #F0F6F9; border-color: {PRIMARY}; }}
QMessageBox QPushButton:default {{ background: {PRIMARY}; color: #FFFFFF; border-color: {PRIMARY}; }}
QToolTip {{ background: #FFFFFF; color: {INK}; border: 1px solid {LINE}; padding: 4px 6px; }}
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
#yearBadge[state="fail"] {{ background: #C62828; border: 1px solid rgba(255,255,255,0.6); }}
#yearBadge[state="none"] {{ background: rgba(255,255,255,0.08); border: 1px dashed rgba(255,255,255,0.35); }}

/* live status line (bottom) and small state texts */
#statusText {{ font-size: 12px; font-weight: 600; }}
#statusText[kind="ok"] {{ color: #1E7B34; }}
#statusText[kind="check"] {{ color: #B25900; }}
#statusText[kind="warn"] {{ color: #C62828; }}
#statusText[kind="info"] {{ color: {PRIMARY}; }}
#statusText[kind="note"] {{ color: {MUTED}; font-weight: 400; }}
#fileName[empty="true"] {{ color: #9AA7B1; font-weight: 400; font-style: italic; }}
#fileMsg {{ font-size: 11px; color: #B25900; }}
#fileMsg[kind="ok"] {{ color: #1E7B34; }}
#hint {{ font-size: 11px; color: {MUTED}; }}
#hint[kind="warn"] {{ color: #B25900; font-weight: 600; }}
#hint[kind="out"] {{ color: #1E7B34; font-weight: 600; }}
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
QCheckBox {{ spacing: 9px; font-size: 12px; }}
QCheckBox::indicator {{ width: 16px; height: 16px; border: 1px solid #9FB0BC; border-radius: 4px; background: #FFFFFF; }}
QCheckBox::indicator:hover {{ border-color: {PRIMARY}; }}
QCheckBox::indicator:checked {{ background: {PRIMARY}; border-color: {PRIMARY}; image: url("{ICONS}/check.svg"); }}
QLineEdit {{ background: #FFFFFF; border: 1px solid #C9D6DE; border-radius: 9px; padding: 6px 10px;
            font-size: 13px; min-height: 22px; }}
QLineEdit:hover, QLineEdit:focus {{ border-color: {PRIMARY}; }}
QLineEdit[bad="true"] {{ background: #FDECEA; border-color: #C62828; }}
QLineEdit:read-only {{ background: #F4F7F9; color: #42525C; }}
QPushButton#tool {{ background: #FFFFFF; color: #42525C; border: 1px solid #C9D6DE; border-radius: 7px;
                   padding: 3px 8px; font-size: 12px; min-width: 14px; }}
QPushButton#tool:hover {{ background: #F0F6F9; border-color: {PRIMARY}; color: {PRIMARY}; }}
QPushButton#primary:disabled {{ background: #C9D3DA; color: #F4F7F9; }}
QPushButton#secondary:disabled {{ background: #F4F7F9; color: #A3B0B9; border-color: #DDE4E9; }}
QPushButton#tool:disabled {{ color: #B5C0C8; border-color: #E2E8EC; }}
QPushButton#swatch {{ border: 1px solid rgba(0,0,0,0.25); border-radius: 7px; min-height: 26px; }}
#bottomBar {{ background: #FFFFFF; border-top: 1px solid {LINE}; }}
#rangeHead {{ font-size: 11px; font-weight: 700; color: #6B7B86; }}
#hint[kind="bad"] {{ color: #C62828; font-weight: 600; }}
QComboBox:disabled {{ background: #F4F7F9; color: #8A98A3; border-color: #DDE4E9; }}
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
