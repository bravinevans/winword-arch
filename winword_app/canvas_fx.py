from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QColor, QPainter, QPen
from PyQt6.QtWidgets import (
    QWidget, QHBoxLayout, QLabel, QPushButton, QGraphicsDropShadowEffect
)


def apply_paper_shadow(page_widget: QWidget):
    """Applies Word's floating paper drop shadow over the #E6E6E6 workspace desk."""
    shadow = QGraphicsDropShadowEffect(page_widget)
    shadow.setBlurRadius(18)
    shadow.setOffset(0, 3)
    shadow.setColor(QColor(0, 0, 0, 38))
    page_widget.setGraphicsEffect(shadow)


class HeaderFooterModeBanner(QWidget):
    """Contextual Word Header & Footer indicator bar with 'Close Header and Footer' button."""

    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(32)
        self.setStyleSheet(
            "background-color: #EDF4FC; border-bottom: 1px dashed #2B579A; color: #2B579A;"
        )
        hl = QHBoxLayout(self)
        hl.setContentsMargins(14, 2, 14, 2)

        lbl = QLabel("Header & Footer Tools  —  Editing Header / Footer (Document body dimmed)")
        lbl.setStyleSheet("font-size: 11px; font-weight: 600; color: #2B579A; border: none;")
        hl.addWidget(lbl)
        hl.addStretch()

        btn_close = QPushButton("✕ Close Header and Footer")
        btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_close.setStyleSheet("""
            QPushButton {
                background-color: #A4262C; color: #FFFFFF; border: none;
                border-radius: 3px; padding: 3px 10px; font-size: 11px; font-weight: bold;
            }
            QPushButton:hover { background-color: #8E1F24; }
        """)
        btn_close.clicked.connect(self.closed.emit)
        hl.addWidget(btn_close)
        self.hide()


class GridlinesOverlay(QWidget):
    """Transparent toggleable document alignment grid matching Word's View -> Gridlines."""

    def __init__(self, parent: QWidget):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        self.setAttribute(Qt.WidgetAttribute.WA_NoSystemBackground, True)
        self.hide()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setPen(QPen(QColor(43, 87, 154, 34), 1, Qt.PenStyle.DotLine))
        step = 24
        w, h = self.width(), self.height()
        for x in range(step, w, step):
            painter.drawLine(x, 0, x, h)
        for y in range(step, h, step):
            painter.drawLine(0, y, w, y)
        painter.end()
