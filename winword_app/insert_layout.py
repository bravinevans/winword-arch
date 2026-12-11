import math
from PyQt6.QtCore import Qt, QSize
from PyQt6.QtGui import (
    QImage, QPainter, QPen, QBrush, QColor, QFont, QTextCursor,
    QTextCharFormat, QTextBlockFormat, QTextTableFormat, QTextLength
)
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QComboBox, QSpinBox,
    QDoubleSpinBox, QLineEdit, QTextEdit, QPushButton, QLabel, QTableWidget,
    QTableWidgetItem, QColorDialog, QCheckBox, QWidget
)


class EquationEditorDialog(QDialog):
    """Native Unicode / LaTeX-style Equation Builder inserting formatted math blocks."""

    SYMBOLS = [
        ("∑", "\\sum"), ("∫", "\\int"), ("∏", "\\prod"), ("√", "\\sqrt"),
        ("∞", "\\infty"), ("≈", "\\approx"), ("≠", "\\neq"), ("≤", "\\leq"),
        ("≥", "\\geq"), ("±", "\\pm"), ("×", "\\times"), ("÷", "\\div"),
        ("∂", "\\partial"), ("∇", "\\nabla"), ("α", "\\alpha"), ("β", "\\beta"),
        ("θ", "\\theta"), ("λ", "\\lambda"), ("π", "\\pi"), ("Ω", "\\Omega"),
    ]

    def __init__(self, on_insert, parent=None):
        super().__init__(parent)
        self.on_insert = on_insert
        self.setWindowTitle("Equation Editor")
        self.resize(480, 290)
        vl = QVBoxLayout(self)

        grid = QHBoxLayout()
        for sym, _ in self.SYMBOLS[:10]:
            b = QPushButton(sym)
            b.setFixedSize(36, 30)
            b.clicked.connect(lambda _, s=sym: self.ed.insertPlainText(s))
            grid.addWidget(b)
        vl.addLayout(grid)

        grid2 = QHBoxLayout()
        for sym, _ in self.SYMBOLS[10:]:
            b = QPushButton(sym)
            b.setFixedSize(36, 30)
            b.clicked.connect(lambda _, s=sym: self.ed.insertPlainText(s))
            grid2.addWidget(b)
        vl.addLayout(grid2)

        self.ed = QTextEdit("E = mc²   |   ∫₀^∞ e^(-x²) dx = √π / 2")
        self.ed.setFont(QFont("Liberation Serif", 14))
        self.ed.setMaximumHeight(95)
        vl.addWidget(self.ed)

        row = QHBoxLayout()
        row.addStretch()
        ins = QPushButton("Insert Equation")
        ins.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 16px; border: none; border-radius: 3px;")
        ins.clicked.connect(self._insert)
        row.addWidget(ins)
        vl.addLayout(row)

    def _insert(self):
        self.on_insert(self.ed.toPlainText().strip())
        self.accept()


class ChartBuilderDialog(QDialog):
    """Embedded Chart generator rendering high-DPI Bar, Line, or Pie charts directly onto the canvas."""

    def __init__(self, on_insert_image, parent=None):
        super().__init__(parent)
        self.on_insert_image = on_insert_image
        self.setWindowTitle("Insert Chart")
        self.resize(500, 380)
        vl = QVBoxLayout(self)

        top = QHBoxLayout()
        top.addWidget(QLabel("Chart Type:"))
        self.type_cb = QComboBox()
        self.type_cb.addItems(["Clustered Column (Bar)", "Line Chart", "Pie Chart"])
        top.addWidget(self.type_cb)
        top.addWidget(QLabel("Title:"))
        self.title_ed = QLineEdit("Quarterly Performance")
        top.addWidget(self.title_ed)
        vl.addLayout(top)

        self.tbl = QTableWidget(4, 2)
        self.tbl.setHorizontalHeaderLabels(["Category", "Value"])
        defaults = [("Q1", "42"), ("Q2", "68"), ("Q3", "55"), ("Q4", "91")]
        for r, (k, v) in enumerate(defaults):
            self.tbl.setItem(r, 0, QTableWidgetItem(k))
            self.tbl.setItem(r, 1, QTableWidgetItem(v))
        vl.addWidget(self.tbl)

        row = QHBoxLayout()
        row.addStretch()
        ok = QPushButton("Insert Chart")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 16px; border: none; border-radius: 3px;")
        ok.clicked.connect(self._render_and_insert)
        row.addWidget(ok)
        vl.addLayout(row)

    def _render_and_insert(self):
        rows = []
        for r in range(self.tbl.rowCount()):
            k_it = self.tbl.item(r, 0)
            v_it = self.tbl.item(r, 1)
            if k_it and v_it and k_it.text().strip():
                try:
                    rows.append((k_it.text().strip(), float(v_it.text().strip())))
                except ValueError:
                    pass
        if not rows:
            return

        w, h = 540, 300
        img = QImage(w, h, QImage.Format.Format_ARGB32)
        img.fill(QColor("#FFFFFF"))
        p = QPainter(img)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setPen(QPen(QColor("#D2D0CE"), 1))
        p.drawRect(0, 0, w - 1, h - 1)

        p.setPen(QPen(QColor("#252423"), 1))
        p.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        p.drawText(0, 10, w, 28, Qt.AlignmentFlag.AlignCenter, self.title_ed.text().strip() or "Chart")

        palette = [QColor("#2B579A"), QColor("#4472C4"), QColor("#ED7D31"), QColor("#70AD47"), QColor("#FFC000"), QColor("#5B9BD5")]
        ctype = self.type_cb.currentText()
        max_v = max(v for _, v in rows) or 1.0

        if "Pie" in ctype:
            total = sum(max(0.0, v) for _, v in rows) or 1.0
            start_angle = 0
            rect_x, rect_y, dia = 70, 55, 200
            for idx, (label, val) in enumerate(rows):
                span = int(round((max(0.0, val) / total) * 360 * 16))
                col = palette[idx % len(palette)]
                p.setBrush(QBrush(col))
                p.setPen(QPen(QColor("#FFFFFF"), 2))
                p.drawPie(rect_x, rect_y, dia, dia, start_angle, span)
                start_angle += span
                # Legend
                ly = 70 + idx * 28
                p.fillRect(310, ly, 14, 14, col)
                p.setPen(QPen(QColor("#323130"), 1))
                p.setFont(QFont("Segoe UI", 10))
                p.drawText(332, ly + 12, f"{label}: {val:g}")
        else:
            left, top_m, right, bottom = 55, 50, 30, 42
            plot_w = w - left - right
            plot_h = h - top_m - bottom
            p.setPen(QPen(QColor("#8A8886"), 1))
            p.drawLine(left, top_m, left, top_m + plot_h)
            p.drawLine(left, top_m + plot_h, left + plot_w, top_m + plot_h)

            step_x = plot_w / len(rows)
            pts = []
            for idx, (label, val) in enumerate(rows):
                bar_h = int((max(0.0, val) / max_v) * (plot_h - 16))
                cx = int(left + idx * step_x + step_x * 0.5)
                cy = top_m + plot_h - bar_h
                pts.append((cx, cy))
                if "Column" in ctype:
                    bw = max(18, int(step_x * 0.52))
                    p.fillRect(cx - bw // 2, cy, bw, bar_h, palette[idx % len(palette)])
                p.setPen(QPen(QColor("#323130"), 1))
                p.setFont(QFont("Segoe UI", 9))
                p.drawText(int(left + idx * step_x), top_m + plot_h + 6, int(step_x), 20, Qt.AlignmentFlag.AlignCenter, label)
                p.drawText(cx - 25, cy - 18, 50, 16, Qt.AlignmentFlag.AlignCenter, f"{val:g}")

            if "Line" in ctype and len(pts) > 1:
                p.setPen(QPen(QColor("#2B579A"), 3))
                for i in range(len(pts) - 1):
                    p.drawLine(pts[i][0], pts[i][1], pts[i + 1][0], pts[i + 1][1])
                p.setBrush(QBrush(QColor("#ED7D31")))
                for cx, cy in pts:
                    p.drawEllipse(cx - 4, cy - 4, 8, 8)

        p.end()
        self.on_insert_image(img)
        self.accept()


class PageSetupDialog(QDialog):
    """Full Word Page Setup dialog: custom top/bottom/left/right margins, orientation, and paper size."""

    def __init__(self, state: dict, on_apply, parent=None):
        super().__init__(parent)
        self.on_apply = on_apply
        self.setWindowTitle("Page Setup")
        self.resize(390, 310)
        vl = QVBoxLayout(self)
        form = QFormLayout()

        self.top_sb = QDoubleSpinBox()
        self.top_sb.setRange(0.2, 3.0)
        self.top_sb.setValue(state.get("margin_top_in", 0.5))
        self.top_sb.setSuffix(" in")

        self.bot_sb = QDoubleSpinBox()
        self.bot_sb.setRange(0.2, 3.0)
        self.bot_sb.setValue(state.get("margin_bottom_in", 0.5))
        self.bot_sb.setSuffix(" in")

        self.left_sb = QDoubleSpinBox()
        self.left_sb.setRange(0.2, 3.0)
        self.left_sb.setValue(state.get("margin_left_in", 1.0))
        self.left_sb.setSuffix(" in")

        self.right_sb = QDoubleSpinBox()
        self.right_sb.setRange(0.2, 3.0)
        self.right_sb.setValue(state.get("margin_right_in", 1.0))
        self.right_sb.setSuffix(" in")

        self.orient_cb = QComboBox()
        self.orient_cb.addItems(["Portrait", "Landscape"])
        self.orient_cb.setCurrentText(state.get("orientation", "Portrait"))

        self.paper_cb = QComboBox()
        self.paper_cb.addItems(["Letter (8.5 × 11 in)", "A4 (8.27 × 11.69 in)", "Legal (8.5 × 14 in)"])
        self.paper_cb.setCurrentText(state.get("paper_label", "Letter (8.5 × 11 in)"))

        form.addRow("Top margin:", self.top_sb)
        form.addRow("Bottom margin:", self.bot_sb)
        form.addRow("Left margin:", self.left_sb)
        form.addRow("Right margin:", self.right_sb)
        form.addRow("Orientation:", self.orient_cb)
        form.addRow("Paper size:", self.paper_cb)
        vl.addLayout(form)

        row = QHBoxLayout()
        row.addStretch()
        ok = QPushButton("OK")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 18px; border: none; border-radius: 3px;")
        ok.clicked.connect(self._apply)
        row.addWidget(ok)
        vl.addLayout(row)

    def _apply(self):
        self.on_apply({
            "margin_top_in": self.top_sb.value(),
            "margin_bottom_in": self.bot_sb.value(),
            "margin_left_in": self.left_sb.value(),
            "margin_right_in": self.right_sb.value(),
            "orientation": self.orient_cb.currentText(),
            "paper_label": self.paper_cb.currentText(),
        })
        self.accept()


class WatermarkAndBordersDialog(QDialog):
    """Design tab Watermark, Page Background Color, and Page Border configurator."""

    def __init__(self, on_apply, parent=None):
        super().__init__(parent)
        self.on_apply = on_apply
        self.setWindowTitle("Watermark & Page Borders")
        self.resize(400, 250)
        self._page_color = QColor("#FFFFFF")
        vl = QVBoxLayout(self)
        form = QFormLayout()

        self.wm_ed = QComboBox()
        self.wm_ed.setEditable(True)
        self.wm_ed.addItems(["CONFIDENTIAL", "DRAFT", "DO NOT COPY", "NONE"])
        self.wm_ed.setCurrentText("CONFIDENTIAL")
        form.addRow("Watermark text:", self.wm_ed)

        self.border_cb = QComboBox()
        self.border_cb.addItems(["None", "Box (Thin Gray)", "Box (Word Blue)", "Double Border"])
        form.addRow("Page border:", self.border_cb)

        b_col = QPushButton("Choose Page Color…")
        b_col.clicked.connect(self._pick_col)
        form.addRow("Page color:", b_col)
        vl.addLayout(form)

        row = QHBoxLayout()
        row.addStretch()
        ok = QPushButton("Apply")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 18px; border: none; border-radius: 3px;")
        ok.clicked.connect(self._submit)
        row.addWidget(ok)
        vl.addLayout(row)

    def _pick_col(self):
        c = QColorDialog.getColor(self._page_color, self, "Page Background Color")
        if c.isValid():
            self._page_color = c

    def _submit(self):
        self.on_apply(self.wm_ed.currentText().strip(), self.border_cb.currentText(), self._page_color)
        self.accept()
