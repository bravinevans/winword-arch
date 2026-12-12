from PyQt6.QtCore import Qt, QSize, QPoint, pyqtSignal
from PyQt6.QtGui import QPainter, QPen, QColor, QFont, QFontMetrics, QPolygon, QBrush
from PyQt6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QToolButton, QFrame, QSizePolicy
)
from .icons import fluent_icon


def v_sep() -> QFrame:
    line = QFrame()
    line.setFrameShape(QFrame.Shape.VLine)
    line.setFrameShadow(QFrame.Shadow.Plain)
    line.setFixedWidth(1)
    line.setStyleSheet("background-color: #D2D0CE; border: none; margin-top: 8px; margin-bottom: 8px;")
    return line


def ribbon_btn(
    text: str,
    icon_or_svg: str = "",
    tooltip: str = "",
    large: bool = False,
    checkable: bool = False,
    slot=None,
    svg_name: str = "",
) -> QToolButton:
    resolved_svg = svg_name or (icon_or_svg if icon_or_svg.isascii() and icon_or_svg.replace("_", "").isalnum() else "")
    fallback_char = "" if resolved_svg else icon_or_svg

    btn = QToolButton()
    btn.setCheckable(checkable)
    btn.setToolTip(tooltip or text.replace("\n", " "))
    btn.setCursor(Qt.CursorShape.PointingHandCursor)

    if large:
        if resolved_svg:
            btn.setIcon(fluent_icon(resolved_svg, "#2B579A", 22))
            btn.setIconSize(QSize(28, 28))
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            btn.setText(text)
        else:
            btn.setText(f"{fallback_char}\n{text}" if fallback_char else text)
        fm = QFontMetrics(QFont("Segoe UI", 9))
        lines = text.split("\n")
        max_line_w = max((fm.horizontalAdvance(line) for line in lines), default=44)
        calc_w = max(62, max_line_w + 18)
        btn.setMinimumSize(max(54, calc_w), 72)
        btn.setFixedHeight(72)
        btn.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        btn.setStyleSheet("""
            QToolButton {
                background: transparent;
                border: 1px solid transparent;
                border-radius: 4px;
                color: #252423;
                font-size: 11px;
                padding: 4px 6px;
            }
            QToolButton:hover { background: #E5E5E5; border: 1px solid transparent; }
            QToolButton:pressed, QToolButton:checked { background: #D2E3FC; border: 1px solid transparent; }
        """)
    else:
        if resolved_svg:
            btn.setIcon(fluent_icon(resolved_svg, "#323130", 14))
            btn.setIconSize(QSize(14, 14))
            btn.setToolButtonStyle(
                Qt.ToolButtonStyle.ToolButtonTextBesideIcon if text else Qt.ToolButtonStyle.ToolButtonIconOnly
            )
            btn.setText(text)
        else:
            btn.setText(f"{fallback_char} {text}".strip())
        btn.setFixedHeight(25)
        btn.setStyleSheet("""
            QToolButton {
                background: transparent;
                border: 1px solid transparent;
                border-radius: 4px;
                color: #252423;
                font-size: 11px;
                padding: 2px 7px;
            }
            QToolButton:hover { background: #E5E5E5; border: 1px solid transparent; }
            QToolButton:pressed, QToolButton:checked { background: #D2E3FC; border: 1px solid transparent; color: #2B579A; font-weight: bold; }
        """)

    if slot is not None:
        btn.clicked.connect(slot)
    return btn


class RibbonGroup(QWidget):
    """Authentic Word Ribbon Group with bottom title caption and optional corner dialog launcher."""

    def __init__(self, title: str, on_launch=None, parent=None):
        super().__init__(parent)
        root = QVBoxLayout(self)
        root.setContentsMargins(4, 2, 4, 2)
        root.setSpacing(2)

        controls_area = QWidget(self)
        controls_area.setMinimumHeight(76)
        self.body_layout = QHBoxLayout(controls_area)
        self.body_layout.setContentsMargins(0, 0, 0, 0)
        self.body_layout.setSpacing(3)
        root.addWidget(controls_area, 1)

        footer_row = QWidget(self)
        footer_row.setFixedHeight(18)
        footer = QHBoxLayout(footer_row)
        footer.setContentsMargins(2, 0, 0, 0)
        footer.setSpacing(2)

        lbl = QLabel(title)
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl.setStyleSheet("color: #605E5C; font-size: 10px; background: transparent;")
        footer.addWidget(lbl, 1)

        if on_launch is not None:
            launch_btn = QToolButton()
            launch_btn.setIcon(fluent_icon("launcher", "#605E5C", 14))
            launch_btn.setIconSize(QSize(14, 14))
            launch_btn.setFixedSize(14, 14)
            launch_btn.setToolTip(f"{title} Settings")
            launch_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            launch_btn.setStyleSheet("""
                QToolButton { background: transparent; border: none; border-radius: 2px; }
                QToolButton:hover { background: #E1DFDD; }
            """)
            launch_btn.clicked.connect(on_launch)
            footer.addWidget(launch_btn)

        root.addWidget(footer_row)

    def add_widget(self, w: QWidget):
        self.body_layout.addWidget(w)

    def add_layout(self, l):
        self.body_layout.addLayout(l)


class HorizontalRulerWidget(QWidget):
    """Interactive Word Horizontal Ruler with draggable First-Line, Hanging/Left, and Right indent markers."""

    indentChanged = pyqtSignal(float, float, float)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedHeight(26)
        self.setMouseTracking(True)
        self.margin_px = 96
        self.page_width_px = 816
        self.zoom = 1.0
        self.first_line_px = 0.0
        self.left_indent_px = 0.0
        self.right_indent_px = 0.0
        self._dragging: str | None = None

    def sync_metrics(self, page_width_px: int, margin_px: int, zoom: float = 1.0):
        self.page_width_px = page_width_px
        self.margin_px = margin_px
        self.zoom = zoom
        self.setFixedWidth(int(round(page_width_px * zoom)))
        self.update()

    def set_indents_pt(self, first_line_pt: float, left_pt: float, right_pt: float):
        scale = (96.0 / 72.0) * self.zoom
        self.first_line_px = first_line_pt * scale
        self.left_indent_px = left_pt * scale
        self.right_indent_px = right_pt * scale
        self.update()

    def _marker_positions(self) -> tuple[int, int, int]:
        m = min(int(round(self.margin_px * self.zoom)), self.width() // 3)
        fl_x = int(round(m + self.left_indent_px + self.first_line_px))
        li_x = int(round(m + self.left_indent_px))
        ri_x = int(round(self.width() - m - self.right_indent_px))
        return fl_x, li_x, ri_x

    def mousePressEvent(self, event):
        if event.button() != Qt.MouseButton.LeftButton:
            return
        x = int(event.position().x())
        y = int(event.position().y())
        fl_x, li_x, ri_x = self._marker_positions()
        if abs(x - fl_x) <= 7 and y <= 13:
            self._dragging = "first_line"
        elif abs(x - li_x) <= 7 and y >= 12:
            self._dragging = "left_indent"
        elif abs(x - ri_x) <= 7:
            self._dragging = "right_indent"

    def mouseMoveEvent(self, event):
        x = event.position().x()
        y = int(event.position().y())
        m = min(int(round(self.margin_px * self.zoom)), self.width() // 3)

        if self._dragging is None:
            fl_x, li_x, ri_x = self._marker_positions()
            if (abs(x - fl_x) <= 7 and y <= 13) or (abs(x - li_x) <= 7 and y >= 12) or abs(x - ri_x) <= 7:
                self.setCursor(Qt.CursorShape.SizeHorCursor)
            else:
                self.setCursor(Qt.CursorShape.ArrowCursor)
            return

        if self._dragging == "first_line":
            target = max(float(m), min(float(self.width() - m - 20), x))
            self.first_line_px = target - (m + self.left_indent_px)
        elif self._dragging == "left_indent":
            target = max(float(m), min(float(self.width() - m - 20), x))
            self.left_indent_px = target - m
        elif self._dragging == "right_indent":
            target = max(float(m + 20), min(float(self.width() - m), x))
            self.right_indent_px = (self.width() - m) - target

        self.update()
        inv_scale = 72.0 / max(24.0, 96.0 * self.zoom)
        self.indentChanged.emit(
            round(self.first_line_px * inv_scale, 1),
            round(self.left_indent_px * inv_scale, 1),
            round(self.right_indent_px * inv_scale, 1),
        )

    def mouseReleaseEvent(self, event):
        self._dragging = None

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        w = self.width()
        h = self.height()
        painter.fillRect(0, 0, w, h, QColor("#F3F3F3"))

        m = min(int(round(self.margin_px * self.zoom)), w // 3)
        painter.fillRect(0, 5, m, h - 10, QColor("#D6D6D6"))
        painter.fillRect(m, 5, max(10, w - 2 * m), h - 10, QColor("#FFFFFF"))
        painter.fillRect(w - m, 5, m, h - 10, QColor("#D6D6D6"))

        painter.setPen(QPen(QColor("#8A8886"), 1))
        painter.drawRect(0, 5, w - 1, h - 10)

        ppi = max(24.0, 96.0 * self.zoom)
        step = ppi / 8.0
        painter.setFont(QFont("Segoe UI", 7))
        x = 0.0
        tick = 0
        while x < w:
            ix = int(round(x))
            if tick % 8 == 0:
                inch_num = abs(int(round((x - m) / ppi)))
                if inch_num > 0 and m <= ix <= w - m:
                    painter.setPen(QPen(QColor("#323130"), 1))
                    painter.drawText(ix - 4, 17, str(inch_num))
            elif tick % 4 == 0:
                painter.setPen(QPen(QColor("#605E5C"), 1))
                painter.drawLine(ix, 9, ix, 17)
            else:
                painter.setPen(QPen(QColor("#A19F9D"), 1))
                painter.drawLine(ix, 11, ix, 15)
            x += step
            tick += 1

        fl_x, li_x, ri_x = self._marker_positions()
        painter.setPen(QPen(QColor("#323130"), 1))
        painter.setBrush(QBrush(QColor("#FFFFFF")))

        fl_poly = QPolygon([
            QPoint(fl_x - 5, 2), QPoint(fl_x + 5, 2),
            QPoint(fl_x + 5, 6), QPoint(fl_x, 11), QPoint(fl_x - 5, 6)
        ])
        painter.drawPolygon(fl_poly)

        li_poly = QPolygon([
            QPoint(li_x, 13), QPoint(li_x + 5, 18), QPoint(li_x - 5, 18)
        ])
        painter.drawPolygon(li_poly)
        painter.drawRect(li_x - 5, 19, 10, 5)

        ri_poly = QPolygon([
            QPoint(ri_x, 13), QPoint(ri_x + 5, 18),
            QPoint(ri_x + 5, 23), QPoint(ri_x - 5, 23), QPoint(ri_x - 5, 18)
        ])
        painter.drawPolygon(ri_poly)


class VerticalRulerWidget(QWidget):
    """Synchronized left-edge Word vertical ruler tracking scroll offset and top/bottom page margins."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedWidth(22)
        self.page_height_px = 1056
        self.margin_y_px = 48
        self.scroll_y = 0
        self.zoom = 1.0

    def sync_metrics(self, page_height_px: int, margin_y_px: int, scroll_y: int, zoom: float = 1.0):
        self.page_height_px = max(200, page_height_px)
        self.margin_y_px = margin_y_px
        self.scroll_y = max(0, scroll_y)
        self.zoom = zoom
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        w = self.width()
        h = self.height()
        painter.fillRect(0, 0, w, h, QColor("#E8E8E8"))

        top_offset = 18 - self.scroll_y
        ph = int(round(self.page_height_px * self.zoom))
        my = int(round(self.margin_y_px * self.zoom))

        painter.fillRect(4, top_offset, w - 8, my, QColor("#D6D6D6"))
        painter.fillRect(4, top_offset + my, w - 8, max(20, ph - 2 * my), QColor("#FFFFFF"))
        painter.fillRect(4, top_offset + ph - my, w - 8, my, QColor("#D6D6D6"))

        painter.setPen(QPen(QColor("#8A8886"), 1))
        painter.drawRect(4, top_offset, w - 8, ph)

        ppi = max(24.0, 96.0 * self.zoom)
        step = ppi / 8.0
        painter.setFont(QFont("Segoe UI", 7))
        y = 0.0
        tick = 0
        while y < ph:
            iy = int(round(top_offset + y))
            if 0 <= iy <= h:
                if tick % 8 == 0:
                    inch_num = abs(int(round((y - my) / ppi)))
                    if inch_num > 0 and my <= y <= ph - my:
                        painter.setPen(QPen(QColor("#323130"), 1))
                        painter.drawText(8, iy + 3, str(inch_num))
                elif tick % 4 == 0:
                    painter.setPen(QPen(QColor("#605E5C"), 1))
                    painter.drawLine(8, iy, 16, iy)
                else:
                    painter.setPen(QPen(QColor("#A19F9D"), 1))
                    painter.drawLine(10, iy, 14, iy)
            y += step
            tick += 1
