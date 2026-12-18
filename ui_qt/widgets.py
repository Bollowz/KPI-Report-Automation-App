"""Reusable widgets: cards, pills, severity cards, metric tiles, sidebar step buttons, switches, page shells."""
from PySide6.QtCore import QEasingCurve, QPropertyAnimation, QRectF, Qt, Property
from PySide6.QtGui import QColor, QPainter, QPainterPath
from PySide6.QtWidgets import (
    QAbstractButton, QButtonGroup, QComboBox, QFrame, QGraphicsDropShadowEffect, QHBoxLayout, QLabel, QPushButton,
    QScrollArea, QSizePolicy, QVBoxLayout, QWidget,
)

from .theme import INK, LINE, MUTED, PRIMARY, SEVERITY, ltr

# ---------------------------------------------------------------- small helpers
class NoWheelCombo(QComboBox):
    """The mouse wheel scrolls the page it is in, never silently changes a choice (as in the tkinter window)."""

    def wheelEvent(self, event):
        event.ignore()


def shadow(widget: QWidget, blur: int = 22, dy: int = 3, alpha: int = 22) -> QWidget:
    effect = QGraphicsDropShadowEffect(widget)
    effect.setBlurRadius(blur)
    effect.setOffset(0, dy)
    effect.setColor(QColor(15, 45, 65, alpha))
    widget.setGraphicsEffect(effect)
    return widget


def set_prop(widget: QWidget, name: str, value):
    """Sets a dynamic property used by the style sheet (#x[kind="ok"]) and re-applies the style."""
    if widget.property(name) != value:
        widget.setProperty(name, value)
        widget.style().unpolish(widget)
        widget.style().polish(widget)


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

    def set_on(self, on: bool):
        """Sets the switch without emitting signals (no animation)."""
        self.blockSignals(True)
        self.setChecked(on)
        self.blockSignals(False)
        self._anim.stop()
        self.set_knob(1.0 if on else 0.0)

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
              "pending": ("•", "#8A98A3", "#EEF2F5"), "current": ("•", "#FFFFFF", PRIMARY),
              "fail": ("✕", "#FFFFFF", "#C62828")}

    def __init__(self, name: str, hint: str, status: str):
        super().__init__()
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(54)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 8, 12, 8)
        lay.setSpacing(12)
        self.badge = label("")
        self.badge.setFixedSize(26, 26)
        self.badge.setAlignment(Qt.AlignCenter)
        self.hint = label(hint, "stepHint")
        text = QVBoxLayout()
        text.setSpacing(0)
        text.addWidget(label(name, "stepName"))
        text.addWidget(self.hint)
        lay.addWidget(self.badge)
        lay.addLayout(text, 1)
        for child in self.findChildren(QLabel):
            child.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.set_status(status)

    def set_status(self, status: str, hint: str = None):
        char, fg, bg = self.STATUS[status]
        self.badge.setText(char)
        self.badge.setStyleSheet(f"background: {bg}; color: {fg}; border-radius: 13px; font-size: 13px; "
                                 f"font-weight: 800;")
        if hint is not None:
            self.hint.setText(ltr(hint))


# Detail lines under a notice (like RichNotice in main.py): style -> (colour, weight, italic, indent)
LINE_STYLES = {
    "out":    (INK, 600, False, 0),        # '→ Output: ...'
    "warn":   ("#B25900", 600, False, 0),  # '⚠ ...'
    "bad":    ("#C62828", 700, False, 0),  # the alarming line of a question (red, as in tkinter)
    "new":    (PRIMARY, 600, False, 0),    # '🆕 First-year job ...'
    "note":   (MUTED, 400, True, 0),       # '(...)'
    "detail": ("#42525C", 400, False, 16), # the year words found inside the report
}


class SeverityCard(QFrame):
    """
    A result / notice as a card with a coloured strip on the left (painted, so it follows the radius).
    lines: optional [(style, text)] shown under the text, styles as in LINE_STYLES.
    """

    def __init__(self, kind: str, text: str, title: str = "", radius: int = 10, lines=()):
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
        fg = "#FFFFFF" if kind == "problem" else (INK if kind in ("ok", "info", "note", "check") else color)
        if title:
            t = label(title, "noticeTitle")
            t.setStyleSheet(f"color: {color if kind in ('ok', 'check') else fg};")
            col.addWidget(t)
        if text:
            body = label(text, "noticeText", wrap=True)
            weight = "600" if kind in ("warn", "problem") else "400"
            body.setStyleSheet(f"color: {fg}; font-weight: {weight};"
                               + (f"color: {MUTED};" if kind == "note" else ""))
            body.setTextInteractionFlags(Qt.TextSelectableByMouse)
            col.addWidget(body)
        for style, line in lines:
            color, weight, italic, indent = LINE_STYLES.get(style, LINE_STYLES["detail"])
            lab = label(line, "noticeText", wrap=True)
            lab.setStyleSheet(f"color: {color}; font-weight: {weight};" + (" font-style: italic;" if italic else "")
                              + (f" margin-left: {indent}px;" if indent else ""))
            lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
            col.addWidget(lab)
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
    """Threshold check as a tile: name, big value, limit underneath, pass / fail / no data pill."""

    def __init__(self, name: str, value: str, unit: str, limit: str, passed, tech: str = ""):
        super().__init__()
        self.setObjectName("tile")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(6)
        top = QHBoxLayout()
        top.addWidget(label(name, "tileName", wrap=True), 1, Qt.AlignTop)
        if tech:
            top.addWidget(pill(tech, "info"), 0, Qt.AlignTop)
        lay.addLayout(top)
        lay.addStretch(1)
        row = QHBoxLayout()
        row.setSpacing(5)
        v = label(value, "tileValue")
        v.setStyleSheet(f"color: {'#1E7B34' if passed else '#C62828' if passed is False else MUTED};")
        row.addWidget(v, 0, Qt.AlignBottom)
        row.addWidget(label(unit, "tileUnit"), 0, Qt.AlignBottom)
        row.addStretch(1)
        lay.addLayout(row)
        bottom = QHBoxLayout()
        bottom.addWidget(label(f"Limit {limit}", "tileLimit"))
        bottom.addStretch(1)
        bottom.addWidget(pill(*{True: ("✓ Pass", "ok"), False: ("✕ Fail", "warn"), None: ("? No data", "check")}
                              [passed]))
        lay.addLayout(bottom)
        if passed is False:
            self.setStyleSheet("#tile { border: 1px solid #F1B5B0; background: #FFFAF9; }")
        shadow(self, blur=18, dy=2, alpha=18)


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
