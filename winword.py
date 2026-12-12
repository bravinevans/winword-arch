from PyQt6.QtWidgets import QDoubleSpinBox
from PyQt6.QtGui import QTextOption
#!/usr/bin/env python3
import sys
import os
import html
import re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from winword_app.icons import fluent_icon
from winword_app.chrome import OfficeTitleBar, MiniSelectionToolbar
from winword_app.canvas_fx import apply_paper_shadow, HeaderFooterModeBanner, GridlinesOverlay
from winword_app.widgets import v_sep, ribbon_btn, RibbonGroup, HorizontalRulerWidget, VerticalRulerWidget
from winword_app.backstage import (
    DocumentSecurityAndMetadata, DocumentPropertiesDialog,
    DocumentInspectorDialog, VersionHistoryDialog, MultiFormatDocumentEngine
)
from winword_app.home_tools import (
    ClipboardHistoryDock, FontSettingsDialog, ParagraphSettingsDialog, AdvancedFindReplaceDialog
)
from winword_app.insert_layout import (
    EquationEditorDialog, ChartBuilderDialog, PageSetupDialog, WatermarkAndBordersDialog
)
from winword_app.references_mailings import (
    CitationManagerDialog, MailMergeEngine, RecipientListDialog
)
from winword_app.review_view_dev import (
    NavigationPaneDock, CommentsAndReviewDock, MacroScriptIDEDialog, read_aloud_text
)
import os
import json
import datetime
from pathlib import Path

from PyQt6.QtCore import Qt, QSize, QPoint, QRect, QRectF, QTimer, QUrl, QEvent, QObject, QSettings
from PyQt6.QtGui import (
    QAction, QFont, QColor, QTextCharFormat, QTextImageFormat,
    QTextBlockFormat, QTextListFormat, QTextCursor, QTextTableFormat,
    QTextTableCellFormat, QTextLength, QPainter, QPen, QBrush, QKeySequence,
    QTextDocument, QImage, QPixmap, QDesktopServices, QPageLayout, QPageSize
)
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QToolButton, QPushButton, QLabel, QComboBox, QSpinBox,
    QFrame, QTextEdit, QScrollArea, QStatusBar, QSlider, QFileDialog,
    QColorDialog, QInputDialog, QMessageBox, QDialog,
    QGridLayout, QFormLayout, QLineEdit, QCheckBox, QSplitter, QListWidget, QButtonGroup,
    QListWidgetItem, QStackedLayout, QStackedWidget, QBoxLayout
)
from PyQt6.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog

try:
    import docx
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


AUTOSAVE_DIR = Path.home() / ".local" / "share" / "winword-desktop"
AUTOSAVE_FILE = AUTOSAVE_DIR / "autosave.json"
RECENT_FILE = AUTOSAVE_DIR / "recent.json"


class FramelessResizeFilter(QObject):
    EDGE_WIDTH = 6

    def __init__(self, window: QMainWindow):
        super().__init__(window)
        self.window = window
        self._start_pos: QPoint | None = None
        self._start_geometry: QRect | None = None
        self._edges = Qt.Edge(0)

    def _edge_at(self, pos: QPoint) -> Qt.Edge:
        if self.window.isMaximized():
            return Qt.Edge(0)
        edges = Qt.Edge(0)
        if pos.x() <= self.EDGE_WIDTH:
            edges |= Qt.Edge.LeftEdge
        elif pos.x() >= self.window.width() - self.EDGE_WIDTH:
            edges |= Qt.Edge.RightEdge
        if pos.y() <= self.EDGE_WIDTH:
            edges |= Qt.Edge.TopEdge
        elif pos.y() >= self.window.height() - self.EDGE_WIDTH:
            edges |= Qt.Edge.BottomEdge
        return edges

    @staticmethod
    def _cursor_for_edges(edges: Qt.Edge):
        left = bool(edges & Qt.Edge.LeftEdge)
        right = bool(edges & Qt.Edge.RightEdge)
        top = bool(edges & Qt.Edge.TopEdge)
        bottom = bool(edges & Qt.Edge.BottomEdge)
        if (left and top) or (right and bottom):
            return Qt.CursorShape.SizeFDiagCursor
        if (right and top) or (left and bottom):
            return Qt.CursorShape.SizeBDiagCursor
        if left or right:
            return Qt.CursorShape.SizeHorCursor
        if top or bottom:
            return Qt.CursorShape.SizeVerCursor
        return Qt.CursorShape.ArrowCursor

    def eventFilter(self, watched, event):
        if not isinstance(watched, QWidget) or watched.window() is not self.window:
            return False
        if event.type() not in (
            QEvent.Type.MouseButtonPress,
            QEvent.Type.MouseButtonDblClick,
            QEvent.Type.MouseMove,
            QEvent.Type.MouseButtonRelease,
        ):
            return False

        pos = watched.mapTo(self.window, event.position().toPoint())
        global_pos = event.globalPosition().toPoint()
        if event.type() == QEvent.Type.MouseButtonDblClick:
            page_pos = self.window.page_frame.mapFromGlobal(global_pos)
            if self.window.page_frame.rect().contains(page_pos):
                header_edge = self.window.margin_px // 2 + self.window.header_edit.height()
                footer_edge = self.window.page_frame.height() - self.window.margin_px // 2 - self.window.footer_edit.height()
                if page_pos.y() <= header_edge:
                    self.window.focus_header()
                    return True
                if page_pos.y() >= footer_edge:
                    self.window.focus_footer()
                    return True
                if self.window.ribbon.isTabVisible(self.window.header_footer_idx):
                    self.window._exit_header_footer_mode()
            return False
        if event.type() == QEvent.Type.MouseButtonPress:
            if event.button() != Qt.MouseButton.LeftButton:
                return False
            edges = self._edge_at(pos)
            if not edges:
                return False
            handle = self.window.windowHandle()
            if handle is not None and handle.startSystemResize(edges):
                return True
            self._edges = edges
            self._start_pos = global_pos
            self._start_geometry = self.window.geometry()
            return True

        if event.type() == QEvent.Type.MouseMove:
            if self._start_pos is not None and event.buttons() & Qt.MouseButton.LeftButton:
                delta = global_pos - self._start_pos
                geometry = QRect(self._start_geometry)
                if self._edges & Qt.Edge.LeftEdge:
                    geometry.setLeft(min(geometry.right() - self.window.minimumWidth() + 1, geometry.left() + delta.x()))
                if self._edges & Qt.Edge.RightEdge:
                    geometry.setRight(max(geometry.left() + self.window.minimumWidth() - 1, geometry.right() + delta.x()))
                if self._edges & Qt.Edge.TopEdge:
                    geometry.setTop(min(geometry.bottom() - self.window.minimumHeight() + 1, geometry.top() + delta.y()))
                if self._edges & Qt.Edge.BottomEdge:
                    geometry.setBottom(max(geometry.top() + self.window.minimumHeight() - 1, geometry.bottom() + delta.y()))
                self.window.setGeometry(geometry)
                return True
            edges = self._edge_at(pos)
            watched.setCursor(self._cursor_for_edges(edges))
            return False

        if self._start_pos is not None:
            self._start_pos = None
            self._start_geometry = None
            self._edges = Qt.Edge(0)
            watched.unsetCursor()
            return True
        return False


class HorizontalRuler(QWidget):
    def __init__(self, page_width_px=816, margin_px=96, parent=None):
        super().__init__(parent)
        self.page_width_px = page_width_px
        self.margin_px = margin_px
        self.setFixedHeight(22)
        self.setMinimumWidth(page_width_px)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor("#F3F2F1"))

        start_x = max(0, (self.width() - self.page_width_px) // 2)
        active_x = start_x + self.margin_px
        active_w = max(40, self.page_width_px - (2 * self.margin_px))

        painter.fillRect(start_x, 3, self.margin_px, 16, QColor("#D2D0CE"))
        painter.fillRect(active_x, 3, active_w, 16, QColor("#FFFFFF"))
        painter.fillRect(active_x + active_w, 3, self.margin_px, 16, QColor("#D2D0CE"))

        painter.setPen(QPen(QColor("#8A8886"), 1))
        painter.drawRect(start_x, 3, self.page_width_px, 16)

        dpi = 96
        painter.setFont(QFont("Segoe UI", 7))
        painter.setPen(QPen(QColor("#323130"), 1))

        total_inches = self.page_width_px // dpi
        for i in range(total_inches + 1):
            x = start_x + i * dpi
            if i > 0:
                painter.drawText(x - 4, 14, str(i))
            for sub in range(1, 8):
                sx = x + int(sub * (dpi / 8))
                if sx > start_x + self.page_width_px:
                    break
                tick_h = 6 if sub == 4 else 3
                painter.drawLine(sx, 11 - tick_h // 2, sx, 11 + tick_h // 2)

        painter.setBrush(QBrush(QColor("#2B579A")))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.drawPolygon(*[QPoint(active_x - 4, 3), QPoint(active_x + 4, 3), QPoint(active_x, 8)])
        painter.drawPolygon(*[QPoint(active_x - 4, 19), QPoint(active_x + 4, 19), QPoint(active_x, 14)])
        rx = active_x + active_w
        painter.drawPolygon(*[QPoint(rx - 4, 19), QPoint(rx + 4, 19), QPoint(rx, 14)])


class VerticalRuler(QWidget):
    def __init__(self, page_height_px=1056, margin_px=96, parent=None):
        super().__init__(parent)
        self.page_height_px = page_height_px
        self.margin_px = margin_px
        self.setFixedWidth(22)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.fillRect(self.rect(), QColor("#F3F2F1"))
        painter.setPen(QPen(QColor("#D2D0CE"), 1))
        painter.drawLine(self.width() - 1, 0, self.width() - 1, self.height())

        dpi = 96
        painter.setFont(QFont("Segoe UI", 7))
        painter.setPen(QPen(QColor("#323130"), 1))

        y = 0
        inch = 0
        while y <= self.height():
            if inch > 0 and y < self.height():
                painter.drawText(5, y + 3, str(inch))
            painter.drawLine(14, y, 20, y)
            y += dpi // 2
            inch += 1 if y % dpi == 0 else 0


class PaginatedPageFrame(QFrame):
    def __init__(self, page_width_px=816, page_height_px=1056, parent=None):
        super().__init__(parent)
        self.page_width_px = page_width_px
        self.page_height_px = page_height_px
        self.page_bg_hex = "#FFFFFF"
        self.border_hex = "#C8C6C4"
        self.border_style = "None"
        self.watermark_text = ""
        self.setFixedWidth(page_width_px)
        self.setMinimumHeight(page_height_px)
        self._apply_frame_style()

    def _apply_frame_style(self):
        self.setStyleSheet(
            f"PaginatedPageFrame {{ background-color: {self.page_bg_hex}; border: 1px solid {self.border_hex}; }}"
        )

    def _draw_margin_crop_marks(self, painter: QPainter, top_y: int, page_h: int, margin_x: int = 96, margin_y: int = 48):
        painter.setPen(QPen(QColor("#B3B0AD"), 1))
        arm = 14
        x0, x1 = margin_x, self.width() - margin_x
        y0, y1 = top_y + margin_y, top_y + page_h - margin_y
        painter.drawLine(x0 - arm, y0, x0, y0)
        painter.drawLine(x0, y0 - arm, x0, y0)
        painter.drawLine(x1, y0, x1 + arm, y0)
        painter.drawLine(x1, y0 - arm, x1, y0)
        painter.drawLine(x0 - arm, y1, x0, y1)
        painter.drawLine(x0, y1, x0, y1 + arm)
        painter.drawLine(x1, y1, x1 + arm, y1)
        painter.drawLine(x1, y1, x1, y1 + arm)

    def paintEvent(self, event):
        super().paintEvent(event)
        painter = QPainter(self)
        h = self.height()
        ph = max(200, self.page_height_px)
        self._draw_margin_crop_marks(painter, 0, ph)
        if self.watermark_text:
            painter.save()
            painter.setOpacity(0.16)
            painter.setPen(QColor("#605E5C"))
            painter.setFont(QFont("Segoe UI", 34, QFont.Weight.Bold))
            painter.translate(self.width() / 2, min(ph, h) / 2)
            painter.rotate(-35)
            painter.drawText(QRect(-self.width(), -30, self.width() * 2, 60), Qt.AlignmentFlag.AlignCenter, self.watermark_text)
            painter.restore()
        if self.border_style == "Double Border":
            painter.setPen(QPen(QColor(self.border_hex), 2))
            painter.drawRect(8, 8, self.width() - 17, ph - 17)

        if h > ph:
            gap_h = 18
            y = ph
            page_num = 2
            while y < h:
                painter.fillRect(0, y - (gap_h // 2), self.width(), gap_h, QColor("#E6E6E6"))
                painter.setPen(QPen(QColor("#C8C6C4"), 1))
                painter.drawLine(0, y - (gap_h // 2), self.width(), y - (gap_h // 2))
                painter.drawLine(0, y + (gap_h // 2), self.width(), y + (gap_h // 2))
                painter.setPen(QPen(QColor("#605E5C"), 1))
                painter.setFont(QFont("Segoe UI", 8))
                painter.drawText(self.width() - 62, y + (gap_h // 2) + 14, f"Page {page_num}")
                self._draw_margin_crop_marks(painter, y + (gap_h // 2), ph)
                y += ph
                page_num += 1


class DocumentEditorPane(QTextEdit):
    HANDLE_SIZE = 8

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self._selected_img_pos: int | None = None
        self._selected_img_rect: QRect | None = None
        self._selected_img_fmt: QTextImageFormat | None = None
        self._active_handle: str | None = None
        self._drag_start_pos: QPoint | None = None
        self._drag_start_size: tuple[float, float] | None = None

    def _hit_test_image_at(self, pos: QPoint):
        cur = self.cursorForPosition(pos)
        doc = self.document()
        for check_pos in (cur.position(), max(0, cur.position() - 1)):
            probe = QTextCursor(doc)
            probe.setPosition(check_pos)
            probe.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            cfmt = probe.charFormat()
            if cfmt.isImageFormat():
                ifmt = cfmt.toImageFormat()
                w = ifmt.width()
                h = ifmt.height()
                if w <= 0 or h <= 0:
                    res = doc.resource(QTextDocument.ResourceType.ImageResource, ifmt.name())
                    if isinstance(res, QImage) and not res.isNull():
                        w = float(res.width()) if w <= 0 else w
                        h = float(res.height()) if h <= 0 else h
                if w <= 0:
                    w = 160.0
                if h <= 0:
                    h = 120.0
                start_c = QTextCursor(doc)
                start_c.setPosition(check_pos)
                cr = self.cursorRect(start_c)
                rect = QRect(cr.left(), cr.top(), int(w), int(h))
                if rect.adjusted(-6, -6, 6, 6).contains(pos):
                    return check_pos, rect, ifmt
        return None, None, None

    def _handle_rects(self, rect: QRect) -> dict[str, QRect]:
        hs = self.HANDLE_SIZE
        half = hs // 2
        cx = rect.center().x()
        cy = rect.center().y()
        return {
            "tl": QRect(rect.left() - half, rect.top() - half, hs, hs),
            "tc": QRect(cx - half, rect.top() - half, hs, hs),
            "tr": QRect(rect.right() - half, rect.top() - half, hs, hs),
            "ml": QRect(rect.left() - half, cy - half, hs, hs),
            "mr": QRect(rect.right() - half, cy - half, hs, hs),
            "bl": QRect(rect.left() - half, rect.bottom() - half, hs, hs),
            "bc": QRect(cx - half, rect.bottom() - half, hs, hs),
            "br": QRect(rect.right() - half, rect.bottom() - half, hs, hs),
        }

    def _refresh_selected_image_rect(self):
        if self._selected_img_pos is None:
            return
        doc = self.document()
        if self._selected_img_pos >= doc.characterCount():
            self._clear_image_selection()
            return
        probe = QTextCursor(doc)
        probe.setPosition(self._selected_img_pos)
        probe.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
        cfmt = probe.charFormat()
        if not cfmt.isImageFormat():
            self._clear_image_selection()
            return
        ifmt = cfmt.toImageFormat()
        w = ifmt.width() or 160.0
        h = ifmt.height() or 120.0
        start_c = QTextCursor(doc)
        start_c.setPosition(self._selected_img_pos)
        cr = self.cursorRect(start_c)
        self._selected_img_fmt = ifmt
        self._selected_img_rect = QRect(cr.left(), cr.top(), int(w), int(h))

    def _clear_image_selection(self):
        if self._selected_img_pos is not None:
            self._selected_img_pos = None
            self._selected_img_rect = None
            self._selected_img_fmt = None
            self._active_handle = None
            self.viewport().update()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            pos = event.position().toPoint()
            anchor = self.anchorAt(pos)
            if anchor:
                QDesktopServices.openUrl(QUrl(anchor))
                return
            if self._selected_img_rect is not None and self._selected_img_fmt is not None:
                for name, hrect in self._handle_rects(self._selected_img_rect).items():
                    if hrect.adjusted(-3, -3, 3, 3).contains(pos):
                        self._active_handle = name
                        self._drag_start_pos = pos
                        self._drag_start_size = (
                            float(self._selected_img_rect.width()),
                            float(self._selected_img_rect.height()),
                        )
                        event.accept()
                        return

            img_pos, img_rect, img_fmt = self._hit_test_image_at(pos)
            if img_pos is not None:
                self._selected_img_pos = img_pos
                self._selected_img_rect = img_rect
                self._selected_img_fmt = img_fmt
                self.viewport().update()
            else:
                self._clear_image_selection()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        pos = event.position().toPoint()
        if self._active_handle and self._drag_start_pos and self._drag_start_size and self._selected_img_pos is not None and self._selected_img_fmt is not None:
            dx = pos.x() - self._drag_start_pos.x()
            dy = pos.y() - self._drag_start_pos.y()
            orig_w, orig_h = self._drag_start_size
            aspect = orig_w / max(1.0, orig_h)
            new_w, new_h = orig_w, orig_h

            if "r" in self._active_handle:
                new_w = max(24.0, orig_w + dx)
            elif "l" in self._active_handle:
                new_w = max(24.0, orig_w - dx)

            if "b" in self._active_handle:
                new_h = max(24.0, orig_h + dy)
            elif "t" in self._active_handle:
                new_h = max(24.0, orig_h - dy)

            # Corner handles preserve aspect ratio unless Shift is held
            if len(self._active_handle) == 2 and not (event.modifiers() & Qt.KeyboardModifier.ShiftModifier):
                new_h = max(24.0, new_w / aspect)

            new_fmt = QTextImageFormat(self._selected_img_fmt)
            new_fmt.setWidth(round(new_w))
            new_fmt.setHeight(round(new_h))

            cur = QTextCursor(self.document())
            cur.setPosition(self._selected_img_pos)
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            cur.setCharFormat(new_fmt)

            self._selected_img_fmt = new_fmt
            self._refresh_selected_image_rect()
            self.viewport().update()
            event.accept()
            return

        if self._selected_img_rect is not None:
            cursor_shape = None
            for name, hrect in self._handle_rects(self._selected_img_rect).items():
                if hrect.adjusted(-3, -3, 3, 3).contains(pos):
                    if name in ("tl", "br"):
                        cursor_shape = Qt.CursorShape.SizeFDiagCursor
                    elif name in ("tr", "bl"):
                        cursor_shape = Qt.CursorShape.SizeBDiagCursor
                    elif name in ("ml", "mr"):
                        cursor_shape = Qt.CursorShape.SizeHorCursor
                    else:
                        cursor_shape = Qt.CursorShape.SizeVerCursor
                    break
            if cursor_shape is not None:
                self.viewport().setCursor(cursor_shape)
                return
            self.viewport().setCursor(Qt.CursorShape.IBeamCursor)

        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._active_handle is not None:
            self._active_handle = None
            self._drag_start_pos = None
            self._drag_start_size = None
            self.viewport().update()
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._selected_img_pos is not None:
            self._refresh_selected_image_rect()
            if self._selected_img_rect is not None:
                painter = QPainter(self.viewport())
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
                painter.setPen(QPen(QColor("#2B579A"), 2))
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawRect(self._selected_img_rect)

                painter.setPen(QPen(QColor("#2B579A"), 1))
                painter.setBrush(QBrush(QColor("#FFFFFF")))
                for hrect in self._handle_rects(self._selected_img_rect).values():
                    painter.drawRect(hrect)
                painter.end()

    def keyPressEvent(self, event):
        window = self.window()
        if isinstance(window, WinWordMainWindow) and window._track_changes:
            cursor = self.textCursor()
            if event.key() in (Qt.Key.Key_Backspace, Qt.Key.Key_Delete):
                if not cursor.hasSelection():
                    move = (
                        QTextCursor.MoveOperation.PreviousCharacter
                        if event.key() == Qt.Key.Key_Backspace
                        else QTextCursor.MoveOperation.NextCharacter
                    )
                    cursor.movePosition(move, QTextCursor.MoveMode.KeepAnchor)
                if cursor.hasSelection():
                    fmt = QTextCharFormat()
                    fmt.setForeground(QBrush(QColor("#B50E0E")))
                    fmt.setFontStrikeOut(True)
                    cursor.mergeCharFormat(fmt)
                    self.setTextCursor(cursor)
                event.accept()
                return

            insertion = event.text()
            if insertion and not event.modifiers() & (
                Qt.KeyboardModifier.ControlModifier
                | Qt.KeyboardModifier.AltModifier
                | Qt.KeyboardModifier.MetaModifier
            ):
                super().keyPressEvent(event)
                after = self.textCursor().position()
                start = max(0, after - len(insertion))
                if after > start:
                    changed = QTextCursor(self.document())
                    changed.setPosition(start)
                    changed.setPosition(after, QTextCursor.MoveMode.KeepAnchor)
                    fmt = QTextCharFormat()
                    fmt.setForeground(QBrush(QColor("#B50E0E")))
                    fmt.setFontUnderline(True)
                    changed.mergeCharFormat(fmt)
                    self.setTextCursor(changed)
                return
        super().keyPressEvent(event)

    def _spell_suggestions(self, word: str) -> list[str]:
        import shutil, subprocess
        if not word or not word.isalpha() or len(word) < 2:
            return []
        tool = shutil.which("hunspell") or shutil.which("aspell")
        if not tool:
            return []
        try:
            res = subprocess.run([tool, "-a"], input=word + "\n", text=True, capture_output=True, timeout=0.4)
            for line in res.stdout.splitlines():
                if line.startswith("& ") and ":" in line:
                    raw = line.split(":", 1)[1].strip()
                    return [s.strip() for s in raw.split(",")[:5] if s.strip()]
        except Exception:
            pass
        return []

    def contextMenuEvent(self, event):
        from PyQt6.QtWidgets import QMenu
        menu = QMenu(self)
        menu.setStyleSheet(
            "QMenu { background: #FFFFFF; border: 1px solid #C8C6C4; padding: 4px; color: #252423; font-size: 12px; }"
            "QMenu::item { padding: 5px 22px 5px 14px; }"
            "QMenu::item:selected { background: #E1DFDD; }"
            "QMenu::separator { height: 1px; background: #E1DFDD; margin: 4px 8px; }"
        )

        cur = self.cursorForPosition(event.pos())
        if not self.textCursor().hasSelection():
            wcur = QTextCursor(cur)
            wcur.select(QTextCursor.SelectionType.WordUnderCursor)
            word = wcur.selectedText().strip()
            suggs = self._spell_suggestions(word)
            if suggs:
                for s in suggs:
                    act = menu.addAction(f"✓  {s}")
                    act.triggered.connect(lambda _, repl=s, c=wcur: self._replace_word_cursor(c, repl))
                menu.addSeparator()

        act_cut = menu.addAction("✂  Cut")
        act_cut.setEnabled(self.textCursor().hasSelection())
        act_cut.triggered.connect(self.cut)

        act_copy = menu.addAction("📄  Copy")
        act_copy.setEnabled(self.textCursor().hasSelection())
        act_copy.triggered.connect(self.copy)

        act_paste = menu.addAction("📋  Paste")
        act_paste.triggered.connect(self.paste)

        win = self.window()
        if cur.currentTable() is not None:
            self.setTextCursor(cur)
            menu.addSeparator()
            t_menu = menu.addMenu("⊞  Table Actions")
            t_menu.addAction("Insert Row Above", lambda: win.table_insert_row(above=True))
            t_menu.addAction("Insert Row Below", lambda: win.table_insert_row(above=False))
            t_menu.addAction("Insert Column Left", lambda: win.table_insert_col(left=True))
            t_menu.addAction("Insert Column Right", lambda: win.table_insert_col(left=False))
            t_menu.addSeparator()
            t_menu.addAction("Cell Shading...", win.table_shade_cells)
            t_menu.addAction("Style Header Row", win.table_style_header_row)
            t_menu.addSeparator()
            t_menu.addAction("Delete Row", win.table_delete_row)
            t_menu.addAction("Delete Column", win.table_delete_col)

        menu.exec(event.globalPos())

    def _replace_word_cursor(self, wcur: QTextCursor, replacement: str):
        wcur.insertText(replacement)



def fluent_icon(name: str, color: str = "#2B579A", size: int = 20):
    from PyQt6.QtGui import QIcon, QPixmap
    from PyQt6.QtSvg import QSvgRenderer
    from PyQt6.QtCore import QByteArray

    paths = {
        "paste": '<rect x="6" y="4" width="12" height="16" rx="2" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M9 4V2.5h6V4" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="9" y1="10" x2="15" y2="10" stroke="COLOR" stroke-width="1.5"/><line x1="9" y1="14" x2="13" y2="14" stroke="COLOR" stroke-width="1.5"/>',
        "cut": '<circle cx="6.5" cy="17.5" r="2.5" fill="none" stroke="COLOR" stroke-width="1.7"/><circle cx="17.5" cy="17.5" r="2.5" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="8.3" y1="15.7" x2="18" y2="5" stroke="COLOR" stroke-width="1.7"/><line x1="15.7" y1="15.7" x2="6" y2="5" stroke="COLOR" stroke-width="1.7"/>',
        "copy": '<rect x="8" y="7" width="10" height="13" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M6 16H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h9a1 1 0 0 1 1 1v1" fill="none" stroke="COLOR" stroke-width="1.7"/>',
        "painter": '<path d="M4 4h14v5H4z" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M18 6.5h2.5v4.5H11V14" fill="none" stroke="COLOR" stroke-width="1.7"/><rect x="9.5" y="14" width="3" height="6" rx="1" fill="COLOR"/>',
        "find": '<circle cx="10.5" cy="10.5" r="6" fill="none" stroke="COLOR" stroke-width="1.8"/><line x1="15" y1="15" x2="20" y2="20" stroke="COLOR" stroke-width="1.8"/>',
        "select": '<rect x="4" y="4" width="16" height="16" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6" stroke-dasharray="3 2"/>',
        "page_break": '<path d="M5 3h14v6H5zM5 15h14v6H5z" fill="none" stroke="COLOR" stroke-width="1.6"/><line x1="3" y1="12" x2="21" y2="12" stroke="#2B579A" stroke-width="1.7" stroke-dasharray="2 2"/>',
        "divider": '<line x1="3" y1="12" x2="21" y2="12" stroke="COLOR" stroke-width="2.2"/>',
        "table": '<rect x="3" y="4" width="18" height="16" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="3" y1="9.5" x2="21" y2="9.5" stroke="COLOR" stroke-width="1.5"/><line x1="3" y1="15" x2="21" y2="15" stroke="COLOR" stroke-width="1.5"/><line x1="9" y1="4" x2="9" y2="20" stroke="COLOR" stroke-width="1.5"/><line x1="15" y1="4" x2="15" y2="20" stroke="COLOR" stroke-width="1.5"/>',
        "header": '<rect x="4" y="3" width="16" height="18" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6"/><rect x="6.5" y="5.5" width="11" height="3" fill="#2B579A"/>',
        "footer": '<rect x="4" y="3" width="16" height="18" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6"/><rect x="6.5" y="15.5" width="11" height="3" fill="#2B579A"/>',
        "page_num": '<rect x="4" y="3" width="16" height="18" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6"/><text x="12" y="15" text-anchor="middle" font-size="9" font-weight="bold" fill="#2B579A">#</text>',
        "picture": '<rect x="3" y="4" width="18" height="16" rx="2" fill="none" stroke="COLOR" stroke-width="1.7"/><circle cx="8.5" cy="9" r="1.7" fill="#2B579A"/><path d="M4 18l5.5-5.5 4 4 3-3L20 18" fill="none" stroke="COLOR" stroke-width="1.6"/>',
        "callout": '<rect x="3" y="5" width="18" height="14" rx="2" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="6" y1="5" x2="6" y2="19" stroke="#2B579A" stroke-width="3"/>',
        "link": '<path d="M10 14a4 4 0 0 1 0-6l2-2a4 4 0 0 1 6 6l-1 1" fill="none" stroke="COLOR" stroke-width="1.8"/><path d="M14 10a4 4 0 0 1 0 6l-2 2a4 4 0 0 1-6-6l1-1" fill="none" stroke="COLOR" stroke-width="1.8"/>',
        "date": '<rect x="3" y="5" width="18" height="15" rx="2" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="3" y1="9.5" x2="21" y2="9.5" stroke="COLOR" stroke-width="1.6"/><line x1="8" y1="3" x2="8" y2="7" stroke="COLOR" stroke-width="1.7"/><line x1="16" y1="3" x2="16" y2="7" stroke="COLOR" stroke-width="1.7"/>',
        "symbol": '<text x="12" y="17" text-anchor="middle" font-size="15" font-family="serif" fill="COLOR">Ω</text>',
        "margins": '<rect x="4" y="3" width="16" height="18" rx="1" fill="none" stroke="COLOR" stroke-width="1.6"/><line x1="7.5" y1="3" x2="7.5" y2="21" stroke="#2B579A" stroke-width="1.2" stroke-dasharray="2 1"/><line x1="16.5" y1="3" x2="16.5" y2="21" stroke="#2B579A" stroke-width="1.2" stroke-dasharray="2 1"/>',
        "orient": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M9 12h6m-3-3v6" stroke="#2B579A" stroke-width="1.5"/>',
        "paper": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M15 3v4h4" fill="none" stroke="COLOR" stroke-width="1.5"/>',
        "columns": '<rect x="3" y="4" width="18" height="16" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6"/><line x1="9" y1="6" x2="9" y2="18" stroke="#2B579A" stroke-width="1.6"/><line x1="15" y1="6" x2="15" y2="18" stroke="#2B579A" stroke-width="1.6"/>',
        "toc": '<rect x="4" y="3" width="16" height="18" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.6"/><line x1="7" y1="8" x2="17" y2="8" stroke="#2B579A" stroke-width="1.6"/><line x1="7" y1="12" x2="17" y2="12" stroke="COLOR" stroke-width="1.5"/><line x1="7" y1="16" x2="14" y2="16" stroke="COLOR" stroke-width="1.5"/>',
        "footnote": '<text x="12" y="16" text-anchor="middle" font-size="13" font-weight="bold" fill="#2B579A">AB¹</text>',
        "wordcount": '<rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="COLOR" stroke-width="1.6"/><text x="12" y="15" text-anchor="middle" font-size="9" font-weight="bold" fill="#2B579A">123</text>',
        "focus": '<circle cx="12" cy="12" r="8" fill="none" stroke="#2B579A" stroke-width="1.7"/><circle cx="12" cy="12" r="3" fill="#2B579A"/>',
        "dark": '<path d="M15 4a8 8 0 1 0 5 14A7 7 0 0 1 15 4z" fill="none" stroke="COLOR" stroke-width="1.7"/>',
        "theme": '<rect x="4" y="4" width="16" height="16" rx="2" fill="COLOR" opacity="0.18"/><rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="COLOR" stroke-width="1.7"/>',
        "save": '<path d="M5 3h11l3 3v15H5z" fill="none" stroke="COLOR" stroke-width="1.7"/><rect x="8" y="3" width="7" height="5" fill="none" stroke="COLOR" stroke-width="1.4"/><rect x="8" y="13" width="8" height="8" fill="none" stroke="COLOR" stroke-width="1.4"/>',
        "undo": '<path d="M9 7H5v4" fill="none" stroke="COLOR" stroke-width="1.8"/><path d="M5 11a7 7 0 1 1 2 5" fill="none" stroke="COLOR" stroke-width="1.8"/>',
        "redo": '<path d="M15 7h4v4" fill="none" stroke="COLOR" stroke-width="1.8"/><path d="M19 11a7 7 0 1 0-2 5" fill="none" stroke="COLOR" stroke-width="1.8"/>',
        "print": '<rect x="6" y="3" width="12" height="5" fill="none" stroke="COLOR" stroke-width="1.6"/><rect x="4" y="8" width="16" height="8" rx="1.5" fill="none" stroke="COLOR" stroke-width="1.7"/><rect x="7" y="13" width="10" height="8" fill="none" stroke="COLOR" stroke-width="1.6"/>',
        "blank_doc": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M15 3v4h4" fill="none" stroke="COLOR" stroke-width="1.5"/>',
        "spec_doc": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="9" y1="11" x2="15" y2="11" stroke="COLOR" stroke-width="1.5"/><line x1="9" y1="15" x2="15" y2="15" stroke="COLOR" stroke-width="1.5"/>',
        "report_doc": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><rect x="9" y="13" width="2" height="5" fill="COLOR"/><rect x="13" y="10" width="2" height="8" fill="COLOR"/>',
        "resume_doc": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><circle cx="12" cy="11" r="2.2" fill="none" stroke="COLOR" stroke-width="1.5"/><path d="M8.5 17c.7-2 6.3-2 7 0" fill="none" stroke="COLOR" stroke-width="1.5"/>',
        "notes_doc": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="COLOR" stroke-width="1.7"/><circle cx="9.5" cy="11" r="1" fill="COLOR"/><line x1="12" y1="11" x2="16" y2="11" stroke="COLOR" stroke-width="1.5"/><circle cx="9.5" cy="15" r="1" fill="COLOR"/><line x1="12" y1="15" x2="16" y2="15" stroke="COLOR" stroke-width="1.5"/>',
        "folder": '<path d="M3 6h6l2 2h10v11a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 19V6z" fill="none" stroke="COLOR" stroke-width="1.7"/>',
        "recover": '<path d="M4 12a8 8 0 1 1 2.3 5.6" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M4 16v-4h4" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M12 8v4l3 2" fill="none" stroke="COLOR" stroke-width="1.6"/>',
        "pdf": '<path d="M6 3h9l4 4v14H6z" fill="none" stroke="#A4262C" stroke-width="1.7"/><text x="12" y="16" text-anchor="middle" font-size="7" font-weight="bold" fill="#A4262C">PDF</text>',
        "clear_fmt": '<path d="M5 16l9-9 5 5-5 5H8z" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="4" y1="19" x2="20" y2="19" stroke="COLOR" stroke-width="1.6"/>',
        "highlight": '<path d="M14 4l6 6-8 8H6v-6l8-8z" fill="none" stroke="COLOR" stroke-width="1.7"/><line x1="4" y1="20" x2="20" y2="20" stroke="#FFF100" stroke-width="3"/>',
        "fontcolor": '<text x="12" y="15" text-anchor="middle" font-size="14" font-weight="bold" fill="COLOR">A</text><rect x="5" y="17.5" width="14" height="3" fill="#2B579A"/>',
        "shading": '<path d="M12 4l6 6-6 6-6-6 6-6z" fill="none" stroke="COLOR" stroke-width="1.7"/><path d="M19 14c1.2 1.5 1.5 2.5 1.5 3.2a1.5 1.5 0 0 1-3 0c0-.7.3-1.7 1.5-3.2z" fill="#2B579A"/>',
        "row_above": '<rect x="4" y="9" width="16" height="10" rx="1" fill="none" stroke="COLOR" stroke-width="1.6"/><path d="M12 3v4m-2-2h4" stroke="#2B579A" stroke-width="1.8"/>',
        "row_below": '<rect x="4" y="5" width="16" height="10" rx="1" fill="none" stroke="COLOR" stroke-width="1.6"/><path d="M12 17v4m-2-2h4" stroke="#2B579A" stroke-width="1.8"/>',
        "col_left": '<rect x="9" y="4" width="10" height="16" rx="1" fill="none" stroke="COLOR" stroke-width="1.6"/><path d="M3 12h4M5 10v4" stroke="#2B579A" stroke-width="1.8"/>',
        "col_right": '<rect x="5" y="4" width="10" height="16" rx="1" fill="none" stroke="COLOR" stroke-width="1.6"/><path d="M17 12h4m-2-2v4" stroke="#2B579A" stroke-width="1.8"/>',
        "trash": '<path d="M5 7h14M9 7V4h6v3M7 7l1 13h8l1-13" fill="none" stroke="COLOR" stroke-width="1.6"/>',
    }
    body = paths.get(name, '<circle cx="12" cy="12" r="7" fill="none" stroke="COLOR" stroke-width="1.7"/>').replace("COLOR", color)
    svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{size}" height="{size}">{body}</svg>'
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    p_svg = QPainter(pm)
    renderer.render(p_svg)
    p_svg.end()
    return QIcon(pm)



class TableGridDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Insert Table")
        self.rows = 3
        self.cols = 3
        layout = QGridLayout(self)
        layout.setSpacing(3)
        self.cells = []
        self.status = QLabel("3 × 3 Table")
        self.status.setAlignment(Qt.AlignmentFlag.AlignCenter)

        for r in range(8):
            row_btns = []
            for c in range(10):
                b = QPushButton()
                b.setFixedSize(20, 20)
                b.setStyleSheet("background: #FFFFFF; border: 1px solid #8A8886;")
                b.enterEvent = lambda e, rr=r+1, cc=c+1: self.highlight(rr, cc)
                b.clicked.connect(lambda _, rr=r+1, cc=c+1: self.select_size(rr, cc))
                layout.addWidget(b, r, c)
                row_btns.append(b)
            self.cells.append(row_btns)

        layout.addWidget(self.status, 8, 0, 1, 10)
        self.highlight(3, 3)

    def highlight(self, r, c):
        self.rows, self.cols = r, c
        self.status.setText(f"{r} × {c} Table")
        for ri in range(8):
            for ci in range(10):
                active = (ri < r and ci < c)
                self.cells[ri][ci].setStyleSheet(
                    "background: #C7E0F4; border: 1px solid #2B579A;"
                    if active else "background: #FFFFFF; border: 1px solid #8A8886;"
                )

    def select_size(self, r, c):
        self.rows, self.cols = r, c
        self.accept()


class FindReplaceDialog(QDialog):
    def __init__(self, editor: QTextEdit, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("Find and Replace")
        self.setFixedWidth(380)
        layout = QVBoxLayout(self)

        layout.addWidget(QLabel("Find what:"))
        self.find_input = QLineEdit()
        layout.addWidget(self.find_input)

        layout.addWidget(QLabel("Replace with:"))
        self.replace_input = QLineEdit()
        layout.addWidget(self.replace_input)

        self.case_cb = QCheckBox("Match case")
        layout.addWidget(self.case_cb)

        btns = QHBoxLayout()
        b_find = QPushButton("Find Next")
        b_rep = QPushButton("Replace")
        b_all = QPushButton("Replace All")
        b_find.clicked.connect(self.find_next)
        b_rep.clicked.connect(self.replace_one)
        b_all.clicked.connect(self.replace_all)
        btns.addWidget(b_find)
        btns.addWidget(b_rep)
        btns.addWidget(b_all)
        layout.addLayout(btns)

    def find_next(self):
        query = self.find_input.text()
        if not query:
            return
        flags = QTextDocument.FindFlag.FindCaseSensitively if self.case_cb.isChecked() else QTextDocument.FindFlag(0)
        if not self.editor.find(query, flags):
            cursor = self.editor.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(cursor)
            self.editor.find(query, flags)

    def replace_one(self):
        cursor = self.editor.textCursor()
        if cursor.hasSelection() and cursor.selectedText() == self.find_input.text():
            cursor.insertText(self.replace_input.text())
        self.find_next()

    def replace_all(self):
        query = self.find_input.text()
        rep = self.replace_input.text()
        if not query:
            return
        cursor = self.editor.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.editor.setTextCursor(cursor)
        count = 0
        flags = QTextDocument.FindFlag.FindCaseSensitively if self.case_cb.isChecked() else QTextDocument.FindFlag(0)
        while self.editor.find(query, flags):
            self.editor.textCursor().insertText(rep)
            count += 1
        QMessageBox.information(self, "Replace All", f"Replaced {count} occurrence(s).")


class BackstagePanel(QWidget):
    def __init__(self, win: "WinWordMainWindow", parent=None):
        super().__init__(parent)
        self.win = win
        self.nav_buttons: list[QPushButton] = []
        self._build()

    def _build(self):
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left Word Blue Backstage Rail
        rail = QWidget()
        rail.setFixedWidth(200)
        rail.setStyleSheet("background-color: #2B579A;")
        rail_layout = QVBoxLayout(rail)
        rail_layout.setContentsMargins(0, 14, 0, 16)
        rail_layout.setSpacing(2)

        back_row = QHBoxLayout()
        back_row.setContentsMargins(16, 0, 16, 12)
        btn_back = QPushButton("←")
        btn_back.setFixedSize(34, 34)
        btn_back.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_back.setToolTip("Back to Document (Esc)")
        btn_back.setStyleSheet("""
            QPushButton {
                color: #FFFFFF; background: transparent;
                border: 2px solid #FFFFFF; border-radius: 17px;
                font-size: 16px; font-weight: bold;
            }
            QPushButton:hover { background: #1E3F72; }
        """)
        btn_back.clicked.connect(self.win.close_backstage)
        back_row.addWidget(btn_back)
        back_row.addStretch()
        rail_layout.addLayout(back_row)

        def rail_item(label: str, page_idx: int | None = None, action=None):
            b = QPushButton(label)
            b.setCheckable(page_idx is not None)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setFixedHeight(38)
            b.setStyleSheet("""
                QPushButton {
                    color: #FFFFFF; background: transparent; border: none;
                    text-align: left; padding-left: 22px; font-size: 13px;
                }
                QPushButton:hover { background: #1E3F72; }
                QPushButton:checked { background: #1E3F72; font-weight: bold; border-left: 4px solid #FFFFFF; padding-left: 18px; }
            """)
            if page_idx is not None:
                self.nav_buttons.append(b)
                b.clicked.connect(lambda _, idx=page_idx: self.switch_page(idx))
            elif action is not None:
                b.clicked.connect(action)
            rail_layout.addWidget(b)
            return b

        def rail_divider():
            sep = QFrame()
            sep.setFixedHeight(1)
            sep.setStyleSheet("background: #4B74B5; margin: 6px 18px;")
            rail_layout.addWidget(sep)

        rail_item("Home", page_idx=0)
        rail_item("New", page_idx=1)
        rail_item("Open", page_idx=2)
        rail_divider()
        rail_item("Info", page_idx=3)
        rail_item("Save", action=self._bs_save)
        rail_item("Save As", action=self._bs_save_as)
        rail_item("Print", page_idx=4)
        rail_item("Export", page_idx=5)
        rail_item("Close", action=self._bs_close_doc)
        rail_item("Share", action=self._bs_share)
        rail_divider()
        rail_item("Account", page_idx=6)
        rail_item("Options", page_idx=7)
        rail_layout.addStretch()

        root.addWidget(rail)

        # Right Backstage Content Surface
        right_panel = QWidget()
        right_panel.setStyleSheet("background-color: #F3F2F1;")
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(36, 28, 36, 28)
        right_layout.setSpacing(16)

        self.stack = QStackedWidget()
        self.stack.addWidget(self._build_home_page())
        self.stack.addWidget(self._build_new_page())
        self.stack.addWidget(self._build_open_page())
        self.stack.addWidget(self._build_info_page())
        self.stack.addWidget(self._build_print_page())
        self.stack.addWidget(self._build_export_page())
        self.stack.addWidget(self._build_account_page())
        self.stack.addWidget(self._build_options_page())

        right_layout.addWidget(self.stack)
        root.addWidget(right_panel, 1)

        self.switch_page(0)

    def _template_card(self, title: str, subtitle: str, icon_txt: str, callback) -> QPushButton:
        card = QPushButton()
        card.setFixedSize(164, 190)
        card.setCursor(Qt.CursorShape.PointingHandCursor)
        card.setStyleSheet("""
            QPushButton {
                background: #FFFFFF; border: 1px solid #D2D0CE; border-radius: 2px;
                text-align: left; padding: 10px;
            }
            QPushButton:hover { border: 2px solid #2B579A; background: #FAFCFF; }
        """)
        vl = QVBoxLayout(card)
        vl.setContentsMargins(6, 6, 6, 6)
        vl.setSpacing(6)

        preview = QLabel()
        preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        preview.setFixedHeight(90)
        preview.setStyleSheet("background: #F8F8F8; border: 1px solid #E1DFDD;")
        preview.setPixmap(fluent_icon(icon_txt, "#2B579A", 42).pixmap(42, 42))
        vl.addWidget(preview)

        lbl_t = QLabel(title)
        lbl_t.setWordWrap(True)
        lbl_t.setStyleSheet("color: #252423; font-weight: 600; font-size: 12px; background: transparent;")
        vl.addWidget(lbl_t)

        lbl_s = QLabel(subtitle)
        lbl_s.setWordWrap(True)
        lbl_s.setStyleSheet("color: #605E5C; font-size: 10px; background: transparent;")
        vl.addWidget(lbl_s)

        card.clicked.connect(callback)
        return card

    def _action_tile(self, title: str, desc: str, icon_txt: str, callback) -> QPushButton:
        btn = QPushButton()
        btn.setFixedSize(320, 64)
        btn.setCursor(Qt.CursorShape.PointingHandCursor)
        btn.setStyleSheet("""
            QPushButton {
                background: #FFFFFF; border: 1px solid #D2D0CE; border-radius: 2px;
                padding: 8px 12px;
            }
            QPushButton:hover { border: 1px solid #2B579A; background: #F3F9FD; }
        """)
        hl = QHBoxLayout(btn)
        hl.setContentsMargins(6, 4, 6, 4)
        hl.setSpacing(12)

        ico = QLabel()
        ico.setFixedWidth(34)
        ico.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ico.setStyleSheet("background: transparent;")
        ico.setPixmap(fluent_icon(icon_txt, "#2B579A", 24).pixmap(24, 24))
        hl.addWidget(ico)

        tl = QVBoxLayout()
        tl.setSpacing(2)
        t1 = QLabel(title)
        t1.setStyleSheet("font-weight: 600; font-size: 13px; color: #252423; background: transparent;")
        t2 = QLabel(desc)
        t2.setStyleSheet("font-size: 11px; color: #605E5C; background: transparent;")
        tl.addWidget(t1)
        tl.addWidget(t2)
        hl.addLayout(tl, 1)

        btn.clicked.connect(callback)
        return btn

    def _build_home_page(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(16)

        hr = datetime.datetime.now().hour
        greet_txt = "Good morning" if hr < 12 else ("Good afternoon" if hr < 18 else "Good evening")
        greet = QLabel(greet_txt)
        greet.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(greet)

        sub_new = QLabel("New")
        sub_new.setStyleSheet("font-size: 14px; font-weight: 600; color: #323130;")
        layout.addWidget(sub_new)

        cards_container = QWidget()
        cards_row = QHBoxLayout(cards_container)
        cards_row.setContentsMargins(0, 0, 0, 0)
        cards_row.setSpacing(14)
        cards_row.addWidget(self._template_card("Blank document", "Standard Letter", "blank_doc", self._bs_new_blank))
        cards_row.addWidget(self._template_card("Single spaced (blank)", "Simple blank page", "blank_doc", lambda: self._bs_template("single")))
        cards_row.addWidget(self._template_card("Sample Architecture Spec", "Architecture layout", "spec_doc", self._bs_sample))
        cards_row.addWidget(self._template_card("Executive Technical Report", "Executive summary", "report_doc", lambda: self._bs_template("report")))
        cards_row.addWidget(self._template_card("Modern Chronological Resume", "Clean CV layout", "resume_doc", lambda: self._bs_template("resume")))
        cards_row.addWidget(self._template_card("APA 7th Research Paper", "Academic paper", "report_doc", lambda: self._bs_template("apa")))
        cards_row.addWidget(self._template_card("Business Cover Letter", "Professional letter", "report_doc", lambda: self._bs_template("cover_letter")))
        cards_row.addWidget(self._template_card("Meeting Notes", "Agenda & actions", "notes_doc", lambda: self._bs_template("notes")))
        cards_row.addStretch()
        cards_scroll = QScrollArea()
        cards_scroll.setWidgetResizable(True)
        cards_scroll.setFrameShape(QFrame.Shape.NoFrame)
        cards_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        cards_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        cards_scroll.setFixedHeight(205)
        cards_scroll.setWidget(cards_container)
        layout.addWidget(cards_scroll)

        sub_rec = QLabel("Recent")
        sub_rec.setStyleSheet("font-size: 14px; font-weight: 600; color: #323130; margin-top: 8px;")
        layout.addWidget(sub_rec)

        self.home_recent_list = QListWidget()
        self.home_recent_list.setStyleSheet("""
            QListWidget { background: #FFFFFF; border: 1px solid #D2D0CE; font-size: 12px; }
            QListWidget::item { padding: 8px 12px; border-bottom: 1px solid #F3F2F1; color: #252423; }
            QListWidget::item:hover { background: #E1DFDD; }
        """)
        self.home_recent_list.itemClicked.connect(self._open_recent_item)
        layout.addWidget(self.home_recent_list, 1)

        return w

    def _build_new_page(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(16)

        hdr = QLabel("New")
        hdr.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(hdr)

        grid = QGridLayout()
        grid.setSpacing(14)
        items = [
            ("Blank document", "Empty 8.5 × 11 in page", "blank_doc", self._bs_new_blank),
            ("Single spaced (blank)", "Simple blank page", "blank_doc", lambda: self._bs_template("single")),
            ("Sample Architecture Spec", "Multi-section verification doc", "spec_doc", self._bs_sample),
            ("Executive Technical Report", "Structured engineering report", "report_doc", lambda: self._bs_template("report")),
            ("Modern Chronological Resume", "Curriculum Vitae template", "resume_doc", lambda: self._bs_template("resume")),
            ("APA 7th Research Paper", "Academic paper structure", "report_doc", lambda: self._bs_template("apa")),
            ("Business Cover Letter", "Professional letter", "resume_doc", lambda: self._bs_template("cover_letter")),
            ("Meeting Notes", "Agenda & action items", "notes_doc", lambda: self._bs_template("notes")),
        ]
        for idx, (t, s, ico, fn) in enumerate(items):
            grid.addWidget(self._template_card(t, s, ico, fn), idx // 4, idx % 4)
        grid.setColumnStretch(4, 1)
        layout.addLayout(grid)
        layout.addStretch()
        return w

    def _build_open_page(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(14)

        hdr = QLabel("Open")
        hdr.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(hdr)

        tiles = QHBoxLayout()
        tiles.setSpacing(12)
        tiles.addWidget(self._action_tile("Browse This PC", "Open .docx, .html, .txt, or .md files", "folder", self._bs_open_dialog))
        tiles.addWidget(self._action_tile("Recover Unsaved Draft", "Restore automatic session snapshot (Ctrl+Shift+R)", "recover", self._bs_recover))
        tiles.addStretch()
        layout.addLayout(tiles)

        lbl = QLabel("Recent Documents")
        lbl.setStyleSheet("font-size: 13px; font-weight: 600; color: #323130; margin-top: 6px;")
        layout.addWidget(lbl)

        self.open_recent_list = QListWidget()
        self.open_recent_list.setStyleSheet("""
            QListWidget { background: #FFFFFF; border: 1px solid #D2D0CE; font-size: 12px; }
            QListWidget::item { padding: 8px 12px; border-bottom: 1px solid #F3F2F1; color: #252423; }
            QListWidget::item:hover { background: #E1DFDD; }
        """)
        self.open_recent_list.itemClicked.connect(self._open_recent_item)
        layout.addWidget(self.open_recent_list, 1)
        return w

    def _build_info_page(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(16)

        hdr = QLabel("Info")
        hdr.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(hdr)

        self.info_title_lbl = QLabel("Document1 - Word")
        self.info_title_lbl.setStyleSheet("font-size: 16px; font-weight: 600; color: #2B579A;")
        layout.addWidget(self.info_title_lbl)

        self.info_path_lbl = QLabel("Not saved to disk yet")
        self.info_path_lbl.setStyleSheet("font-size: 12px; color: #605E5C;")
        layout.addWidget(self.info_path_lbl)

        prop_box = QFrame()
        prop_box.setFixedWidth(440)
        prop_box.setStyleSheet("background: #FFFFFF; border: 1px solid #D2D0CE; padding: 12px;")
        pg = QGridLayout(prop_box)
        pg.setSpacing(10)

        self.prop_labels: dict[str, QLabel] = {}
        fields = [
            ("Pages", "1"),
            ("Words", "0"),
            ("Characters", "0"),
            ("Paragraphs", "1"),
            ("Columns", "1"),
            ("Paper Size", "Letter (8.5 × 11 in)"),
            ("Margins", "Normal (1.0 in)"),
            ("Size", "Unsaved"),
            ("Total Editing Time", "0 min"),
            ("Title", "Document1"),
            ("Author", "Bravin Evans Kiplagat"),
        ]
        for row, (k, default_v) in enumerate(fields):
            kl = QLabel(k)
            kl.setStyleSheet("color: #605E5C; font-size: 12px; border: none;")
            vl = QLabel(default_v)
            vl.setStyleSheet("color: #252423; font-weight: 600; font-size: 12px; border: none;")
            pg.addWidget(kl, row, 0)
            pg.addWidget(vl, row, 1)
            self.prop_labels[k] = vl

        layout.addWidget(prop_box)
        info_actions = QHBoxLayout()
        self.protect_document_btn = QPushButton("Protect Document")
        self.protect_document_btn.setCheckable(True)
        self.protect_document_btn.toggled.connect(self._set_document_protected)
        self.inspect_document_btn = QPushButton("Inspect Document")
        self.inspect_document_btn.clicked.connect(
            lambda: DocumentInspectorDialog(
                self.win.sec_meta, self.win.strip_inspected_data, self
            ).exec()
        )
        info_actions.addWidget(self.protect_document_btn)
        info_actions.addWidget(self.inspect_document_btn)
        info_actions.addStretch()
        layout.addLayout(info_actions)
        layout.addStretch()
        return w

    def _set_document_protected(self, protected: bool):
        self.win.editor.setReadOnly(
            protected or self.win.ribbon_mode_cb.currentText() == "Viewing"
        )
        self.win.sec_meta.properties["restrict_editing"] = protected
        self.protect_document_btn.setText("Unprotect Document" if protected else "Protect Document")

    def _build_print_page(self) -> QWidget:
        w = QWidget()
        layout = QHBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(24)

        settings = QWidget()
        settings.setFixedWidth(300)
        settings_layout = QVBoxLayout(settings)
        settings_layout.setContentsMargins(0, 0, 0, 0)
        hdr = QLabel("Print")
        hdr.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        settings_layout.addWidget(hdr)
        form = QFormLayout()
        self.print_copies_sb = QSpinBox()
        self.print_copies_sb.setRange(1, 999)
        self.print_copies_sb.setValue(1)
        self.print_orientation_cb = QComboBox()
        self.print_orientation_cb.addItems(["Portrait", "Landscape"])
        self.print_paper_cb = QComboBox()
        self.print_paper_cb.addItems(["Letter", "A4", "Legal"])
        self.print_margins_cb = QComboBox()
        self.print_margins_cb.addItems(["Normal", "Narrow", "Wide"])
        self.print_orientation_cb.setCurrentText(
            "Landscape" if self.win.page_width_px > self.win.page_height_px else "Portrait"
        )
        self.print_paper_cb.setCurrentText(
            "Legal" if max(self.win.page_width_px, self.win.page_height_px) == 1344 else
            "A4" if self.win.page_width_px in (794, 1123) else "Letter"
        )
        self.print_margins_cb.setCurrentText(
            "Narrow" if self.win.margin_px == 48 else
            "Wide" if self.win.margin_px == 144 else "Normal"
        )
        form.addRow("Copies:", self.print_copies_sb)
        form.addRow("Orientation:", self.print_orientation_cb)
        form.addRow("Paper Size:", self.print_paper_cb)
        form.addRow("Margins:", self.print_margins_cb)
        settings_layout.addLayout(form)
        print_btn = QPushButton("Print")
        print_btn.clicked.connect(self._bs_print)
        preview_btn = QPushButton("Print Preview")
        preview_btn.clicked.connect(self._bs_preview)
        settings_layout.addWidget(print_btn)
        settings_layout.addWidget(preview_btn)
        settings_layout.addStretch()

        self.print_preview_lbl = QLabel()
        self.print_preview_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.print_preview_lbl.setMinimumSize(320, 420)
        self.print_preview_lbl.setStyleSheet("background: #E1DFDD; border: 1px solid #C8C6C4;")
        layout.addWidget(settings)
        layout.addWidget(self.print_preview_lbl, 1)
        self.win.editor.textChanged.connect(self._refresh_print_preview)
        self.print_orientation_cb.currentTextChanged.connect(self._apply_print_settings)
        self.print_paper_cb.currentTextChanged.connect(self._apply_print_settings)
        self.print_margins_cb.currentTextChanged.connect(self._apply_print_settings)
        return w

    def _build_export_page(self) -> QWidget:
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(14)

        hdr = QLabel("Export")
        hdr.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(hdr)

        layout.addWidget(self._action_tile("Create PDF/XPS Document", "Preserve layout, fonts, headers, and formatting as PDF", "pdf", self._bs_export_pdf))
        layout.addWidget(self._action_tile("Save as Word Document (.docx)", "Save the editable Word format", "save", self._bs_save_as))
        layout.addWidget(self._action_tile("Save as OpenDocument (.odt)", "Convert through LibreOffice when available", "save", lambda: self._export_converted(".odt")))
        layout.addWidget(self._action_tile("Save as Rich Text (.rtf)", "Export rich text", "save", lambda: self._export_converted(".rtf")))
        layout.addWidget(self._action_tile("Export Clean HTML (.html)", "Save formatted HTML", "save", lambda: self._export_text(".html")))
        layout.addWidget(self._action_tile("Export Markdown (.md)", "Save plain Markdown text", "save", lambda: self._export_text(".md")))
        layout.addStretch()
        return w

    def _build_account_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Account")
        title.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(title)
        layout.addWidget(QLabel("Microsoft Word desktop profile"))
        layout.addWidget(QLabel(self.win.sec_meta.properties.get("author", "Author")))
        layout.addStretch()
        return page

    def _build_options_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Options")
        title.setStyleSheet("font-size: 24px; font-weight: 600; color: #252423;")
        layout.addWidget(title)
        auto_save = QCheckBox("Save recovery information every 15 minutes")
        auto_save.setChecked(True)
        auto_save.toggled.connect(
            self.win.set_auto_save_enabled
        )
        layout.addWidget(auto_save)
        layout.addStretch()
        return page

    def switch_page(self, idx: int):
        self.stack.setCurrentIndex(idx)
        for i, btn in enumerate(self.nav_buttons):
            btn.setChecked(i == idx)
        self.refresh_dynamic_data()

    def refresh_dynamic_data(self):
        # Refresh Recent lists
        recents = self.win.load_recent_files()
        for lw in (self.home_recent_list, self.open_recent_list):
            lw.clear()
            if not recents:
                empty = QListWidgetItem("No recent documents yet — open or save a file to populate this list.")
                empty.setFlags(Qt.ItemFlag.NoItemFlags)
                lw.addItem(empty)
            else:
                for path in recents:
                    p = Path(path)
                    item = QListWidgetItem(f"📄  {p.name}   —   {p.parent}")
                    item.setData(Qt.ItemDataRole.UserRole, path)
                    lw.addItem(item)

        # Refresh Info properties
        txt = self.win.editor.toPlainText()
        self.info_title_lbl.setText(self.win.doc_title_label.text())
        self.info_path_lbl.setText(self.win.current_file or "Not saved to disk yet")
        self.prop_labels["Pages"].setText(str(self.win._total_pages()))
        self.prop_labels["Words"].setText(str(len(txt.split())))
        self.prop_labels["Characters"].setText(str(len(txt)))
        self.prop_labels["Paragraphs"].setText(str(self.win.editor.document().blockCount()))
        self.prop_labels["Columns"].setText(str(self.win.column_count))
        is_letter = self.win.page_width_px in (816, 1056)
        orient = "Landscape" if self.win.page_width_px > self.win.page_height_px else "Portrait"
        self.prop_labels["Paper Size"].setText(f"{'Letter' if is_letter else 'A4'} ({orient})")
        self.prop_labels["Margins"].setText("Narrow (0.5 in)" if self.win.margin_px == 48 else "Normal (1.0 in)")
        saved_path = Path(self.win.current_file) if self.win.current_file else None
        size = f"{saved_path.stat().st_size:,} bytes" if saved_path and saved_path.exists() else "Unsaved"
        minutes = int((datetime.datetime.now() - self.win._started_at).total_seconds() // 60)
        self.prop_labels["Size"].setText(size)
        self.prop_labels["Total Editing Time"].setText(f"{minutes} min")
        self.prop_labels["Title"].setText(self.win.sec_meta.properties.get("title") or "Document1")
        self.prop_labels["Author"].setText(self.win.sec_meta.properties.get("author") or "Unknown")
        self._refresh_print_preview()

    def _apply_print_settings(self):
        sizes = {
            "Letter": (816, 1056),
            "A4": (794, 1123),
            "Legal": (816, 1344),
        }
        width, height = sizes[self.print_paper_cb.currentText()]
        if self.print_orientation_cb.currentText() == "Landscape":
            width, height = height, width
        self.win.page_width_px = width
        self.win.page_height_px = height
        self.win.margin_px = {
            "Normal": 96,
            "Narrow": 48,
            "Wide": 144,
        }[self.print_margins_cb.currentText()]
        self.win.page_setup_state.update({
            "orientation": self.print_orientation_cb.currentText(),
            "paper_label": self.print_paper_cb.currentText(),
        })
        self.win._sync_page_geometry()
        self._refresh_print_preview()

    def _refresh_print_preview(self):
        pixmap = QPixmap(300, 400)
        pixmap.fill(QColor("#E1DFDD"))
        painter = QPainter(pixmap)
        page = QRectF(28, 12, 244, 376)
        painter.fillRect(page, QColor("#FFFFFF"))
        painter.setPen(QColor("#C8C6C4"))
        painter.drawRect(page)
        scale = min(
            220 / max(1, self.win.page_width_px),
            352 / max(1, self.win.page_height_px),
        )
        painter.save()
        painter.translate(page.left() + 12, page.top() + 12)
        painter.scale(scale, scale)
        self.win.editor.document().drawContents(
            painter,
            QRectF(
                0,
                0,
                self.win.page_width_px - 24,
                self.win.page_height_px - 24,
            ),
        )
        painter.restore()
        painter.end()
        self.print_preview_lbl.setPixmap(pixmap)

    def _export_text(self, extension: str):
        default = f"Document1{extension}"
        path, _ = QFileDialog.getSaveFileName(
            self, f"Export {extension.upper()}", default
        )
        if not path:
            return
        if extension == ".html":
            content = self.win.editor.toHtml()
        else:
            lines = self.win.editor.toPlainText().splitlines()
            content = "\n".join(
                f"# {line}" if line.strip() and not line.startswith("#") else line
                for line in lines
            )
        Path(path).write_text(content, encoding="utf-8")
        self.win.status_bar.showMessage(f"Exported: {path}", 3500)

    def _export_converted(self, extension: str):
        if not self.win.current_file:
            QMessageBox.information(self, "Export", "Save the document as a Word file first.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, f"Export {extension.upper()}", f"Document1{extension}"
        )
        if not path:
            return
        converted = MultiFormatDocumentEngine.convert_via_libreoffice(
            self.win.current_file, extension
        )
        if converted is None:
            QMessageBox.warning(
                self,
                "Export",
                "LibreOffice is required to export this format.",
            )
            return
        shutil.copy2(converted, path)
        self.win.status_bar.showMessage(f"Exported: {path}", 3500)

    def _open_recent_item(self, item: QListWidgetItem):
        path = item.data(Qt.ItemDataRole.UserRole)
        if not path:
            return
        if not os.path.exists(path):
            QMessageBox.warning(self, "File Not Found", f"Could not find:\n{path}")
            return
        self.win.open_path(path)
        self.win.close_backstage()

    def _bs_new_blank(self):
        self.win.new_file()
        self.win.close_backstage()

    def _bs_sample(self):
        self.win.load_sample_document()
        self.win.close_backstage()

    def _bs_template(self, kind: str):
        self.win.load_template(kind)
        self.win.close_backstage()

    def _bs_open_dialog(self):
        if self.win.open_file():
            self.win.close_backstage()

    def _bs_recover(self):
        self.win.recover_autosave_draft(manual=True)
        self.win.close_backstage()

    def _bs_save(self):
        self.win.save_file()
        self.win.close_backstage()

    def _bs_save_as(self):
        self.win.save_file_as()
        self.win.close_backstage()

    def _bs_print(self):
        self.win.close_backstage()
        self.win.print_document()

    def _bs_preview(self):
        self.win.close_backstage()
        self.win.print_preview()

    def _bs_export_pdf(self):
        self.win.close_backstage()
        self.win.export_pdf()

    def _bs_share(self):
        if not self.win.current_file:
            QMessageBox.information(self, "Share", "Save the document before sharing it.")
            return
        QApplication.clipboard().setText(str(Path(self.win.current_file).resolve()))
        QMessageBox.information(self, "Share", "The saved document path was copied to the clipboard.")

    def _bs_close_doc(self):
        self.win.new_file()
        self.win.close_backstage()


class WinWordMainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowFlags(
            Qt.WindowType.Window
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowSystemMenuHint
            | Qt.WindowType.WindowMinimizeButtonHint
            | Qt.WindowType.WindowMaximizeButtonHint
        )
        self.current_file: str | None = None
        self.zoom_percent = 100
        self.zoom_factor = 1.0
        self.page_width_px = 816
        self.page_height_px = 1056
        self.margin_px = 96
        self.column_count = 1
        self.page_setup_state = {
            "margin_top_in": 0.5,
            "margin_bottom_in": 0.5,
            "margin_left_in": 1.0,
            "margin_right_in": 1.0,
        }
        self.citation_sources: list[dict[str, str]] = []
        self.mail_merge = MailMergeEngine()
        self.sec_meta = DocumentSecurityAndMetadata()
        self.sec_meta.properties["author"] = "Bravin Evans Kiplagat"
        self._track_changes = False
        self.clip_dock = None
        self.nav_dock = None
        self.comments_dock = None
        self._split_view_enabled = False
        self._split_editor: DocumentEditorPane | None = None
        self._focus_mode = False
        self._focus_was_maximized = False
        self._ribbon_collapsed = False
        self._started_at = datetime.datetime.now()
        self._mf_cycle = 0
        self.dark_page = False
        self._syncing_columns = False
        self._copied_format: QTextCharFormat | None = None
        self._copied_block_format: QTextBlockFormat | None = None
        self._format_painter_armed = False
        self._last_ribbon_idx = 1
        self._is_dirty = False
        self._last_zoom_applied = 100
        self._document_style = str(
            QSettings("Bravin Evans", "WinWord Desktop").value("defaultDocumentStyle", "Office")
        )

        self.setWindowTitle("Document1 - Word")
        self.setMinimumSize(840, 600)
        self.resize(1366, 768)

        self._apply_global_styles()
        self._build_ui()
        self._resize_filter = FramelessResizeFilter(self)
        app = QApplication.instance()
        if app is not None:
            app.installEventFilter(self._resize_filter)
            for child in [self, *self.findChildren(QWidget)]:
                child.setMouseTracking(True)
        self.h_ruler.indentChanged.connect(self._apply_ruler_indents)
        self.editor.cursorPositionChanged.connect(self._sync_ruler_from_cursor)
        self.mini_toolbar = MiniSelectionToolbar(self)
        self.editor.selectionChanged.connect(lambda: self.mini_toolbar.update_for_editor(self.editor))
        self._connect_shortcuts()
        self._setup_autosave()
        self.office_title_bar.autosave_btn.toggled.connect(self.set_auto_save_enabled)
        self._update_stats()

    def _apply_global_styles(self):
        self.setStyleSheet("""
            QMainWindow { background-color: #E6E6E6; }
            QTabWidget {
                background-color: #F3F2F1;
            }
            QTabWidget::pane {
                border: 1px solid #E1DFDD;
                border-radius: 6px;
                margin: 3px 8px 4px 8px;
                background-color: #FFFFFF;
            }
            QTabBar::tab {
                background-color: #2B579A;
                color: #FFFFFF;
                padding: 6px 16px;
                font-size: 12px;
                border: none;
            }
            QTabBar::tab:hover { background-color: #1E3F72; }
            QTabBar::tab:selected {
                background-color: #F3F2F1;
                color: #2B579A;
                font-weight: 600;
                border-bottom: 3px solid #2B579A;
            }
            QComboBox, QSpinBox, QDoubleSpinBox {
                background: #FFFFFF;
                border: 1px solid #8A8886;
                border-radius: 2px;
                padding: 1px 5px;
                color: #252423;
                font-size: 11px;
                min-height: 20px;
            }
            QComboBox:hover, QSpinBox:hover, QDoubleSpinBox:hover { border: 1px solid #2B579A; }
            QCheckBox { color: #252423; font-size: 11px; spacing: 6px; background: transparent; }
            QStatusBar { background-color: #2B579A; color: #FFFFFF; font-size: 11px; }
            QStatusBar QLabel { color: #FFFFFF; padding: 0 8px; }
        """)

    def _make_editor_pane(self) -> DocumentEditorPane:
        ed = DocumentEditorPane()
        ed.setAcceptRichText(True)
        ed.setFrameShape(QFrame.Shape.NoFrame)
        ed.setFont(QFont("Calibri", 11))
        text_col = "#F3F2F1" if self.dark_page else "#000000"
        ed.setStyleSheet(
            f"QTextEdit {{ background: transparent; border: none; color: {text_col}; selection-background-color: #C7E0F4; selection-color: #000000; }}"
        )
        ed.viewport().setAutoFillBackground(False)
        ed.viewport().setStyleSheet("background: transparent;")
        ed.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ed.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        ed.setTextInteractionFlags(ed.textInteractionFlags() | Qt.TextInteractionFlag.LinksAccessibleByMouse)
        ed.textChanged.connect(self._on_text_changed)
        ed.cursorPositionChanged.connect(self._sync_toolbar_state)
        ed.cursorPositionChanged.connect(self._update_stats)
        ed.selectionChanged.connect(lambda e=ed: self._set_active_editor(e))
        ed.selectionChanged.connect(self._apply_copied_format_to_selection)
        return ed

    def _set_active_editor(self, ed: QTextEdit):
        if ed in self.column_editors:
            self.editor = ed

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        self.root_stack = QStackedLayout(central)
        self.root_stack.setContentsMargins(0, 0, 0, 0)
        self.root_stack.setSpacing(0)
        self.main_layout = self.root_stack

        # Page 0: Standard Document Workspace
        self.workspace_widget = QWidget()
        root_layout = QVBoxLayout(self.workspace_widget)
        self.workspace_layout = root_layout
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self.office_title_bar = OfficeTitleBar(
            self,
            {
                "save": self.save_file,
                "undo": lambda: self.editor.undo(),
                "redo": lambda: self.editor.redo(),
                "print": self.print_document,
            },
        )
        self.office_title_bar.commandTriggered.connect(self._handle_titlebar_command)
        self.doc_title_label = self.office_title_bar.title_label
        root_layout.insertWidget(0, self.office_title_bar)

        # Ribbon tabs (index 0 triggers Backstage overlay)
        self.ribbon = QTabWidget()
        self.ribbon.setFixedHeight(138)
        self.ribbon.tabBar().setFixedHeight(32)
        self.ribbon.tabBar().setStyleSheet("background-color: #2B579A;")
        self.ribbon.setStyleSheet(
            "QTabWidget::pane { background: #FFFFFF; border: 0; border-bottom: 1px solid #D2D0CE; }"
            "QTabBar::tab { background: transparent; color: #FFFFFF; padding: 6px 12px; border: 0; }"
            "QTabBar::tab:hover { background: #3E6DB5; }"
            "QTabBar::tab:selected { background: #FFFFFF; color: #2B579A; font-weight: bold; "
            "border-top-left-radius: 4px; border-top-right-radius: 4px; }"
        )

        self.ribbon.addTab(QWidget(), "File")
        self.ribbon.addTab(self._build_home_tab(), "Home")
        self.ribbon.addTab(self._build_insert_tab(), "Insert")
        self.ribbon.addTab(self._build_design_tab(), "Design")
        self.ribbon.addTab(self._build_layout_tab(), "Layout")
        self.ribbon.addTab(self._build_references_tab(), "References")
        self.ribbon.addTab(self._build_mailings_tab(), "Mailings")
        self.ribbon.addTab(self._build_review_tab(), "Review")
        self.ribbon.addTab(self._build_view_tab(), "View")
        self.ribbon.addTab(self._build_developer_tab(), "Developer")
        self.table_tools_tab = self._build_table_tools_tab()
        self.table_tools_idx = self.ribbon.addTab(self.table_tools_tab, "Table Tools")
        self.ribbon.setTabVisible(self.table_tools_idx, False)
        self.table_design_idx = self.ribbon.addTab(self._build_table_design_tab(), "Table Design")
        self.table_layout_idx = self.table_tools_idx
        self.ribbon.setTabText(self.table_layout_idx, "Table Layout")
        self.header_footer_idx = self.ribbon.addTab(self._build_header_footer_tab(), "Header & Footer")
        self.ribbon.setTabVisible(self.table_design_idx, False)
        self.ribbon.setTabVisible(self.header_footer_idx, False)
        self.ribbon.tabBar().setTabTextColor(self.table_design_idx, QColor("#185ABD"))
        self.ribbon.tabBar().setTabTextColor(self.table_layout_idx, QColor("#185ABD"))
        self.ribbon.tabBar().setTabTextColor(self.header_footer_idx, QColor("#107C41"))
        self.ribbon.setCurrentIndex(1)
        self.ribbon.currentChanged.connect(self._on_ribbon_tab_changed)
        ribbon_actions = QWidget()
        actions_layout = QHBoxLayout(ribbon_actions)
        actions_layout.setContentsMargins(2, 0, 6, 0)
        actions_layout.setSpacing(4)
        self.ribbon_comments_btn = QPushButton("Comments")
        self.ribbon_comments_btn.setIcon(fluent_icon("comment", "#2B579A", 16))
        self.ribbon_comments_btn.setIconSize(QSize(16, 16))
        self.ribbon_comments_btn.clicked.connect(self.toggle_comments_dock)
        self.ribbon_comments_btn.setStyleSheet(
            "QPushButton { background: #FFFFFF; color: #252423; border: 0; border-radius: 4px; padding: 5px 10px; }"
            "QPushButton:hover { background: #EDF4FC; }"
        )
        self.ribbon_mode_cb = QComboBox()
        self.ribbon_mode_cb.addItems(["Editing", "Reviewing", "Viewing"])
        self.ribbon_mode_cb.setStyleSheet(
            "QComboBox { background: #FFFFFF; color: #252423; border: 0; border-radius: 4px; padding: 4px 8px; }"
            "QComboBox::drop-down { border: 0; }"
        )
        self.ribbon_mode_cb.currentTextChanged.connect(self._set_editing_mode)
        self.ribbon_share_btn = QPushButton("Share")
        self.ribbon_share_btn.clicked.connect(self._share_document)
        self.ribbon_share_btn.setStyleSheet(
            "QPushButton { background: #185ABD; color: white; border: 0; border-radius: 4px; padding: 5px 12px; }"
        )
        self.ribbon_toggle_btn = QToolButton()
        self.ribbon_toggle_btn.setText("^")
        self.ribbon_toggle_btn.setToolTip("Collapse or pin the ribbon")
        self.ribbon_toggle_btn.setStyleSheet(
            "QToolButton { background: transparent; color: #FFFFFF; border: 0; font-size: 15px; padding: 4px; }"
            "QToolButton:hover { background: #3E6DB5; }"
        )
        self.ribbon_toggle_btn.clicked.connect(self.toggle_ribbon_collapse)
        actions_layout.addWidget(self.ribbon_comments_btn)
        actions_layout.addWidget(self.ribbon_mode_cb)
        actions_layout.addWidget(self.ribbon_share_btn)
        actions_layout.addWidget(self.ribbon_toggle_btn)
        self.ribbon.setCornerWidget(ribbon_actions, Qt.Corner.TopRightCorner)
        root_layout.addWidget(self.ribbon)

        # Horizontal ruler
        self.h_ruler = HorizontalRulerWidget()
        self.h_ruler.sync_metrics(self.page_width_px, self.margin_px, 1.0)
        root_layout.addWidget(self.h_ruler, 0, Qt.AlignmentFlag.AlignHCenter)

        # Workspace splitter (Navigation pane + Document canvas)
        self.splitter = QSplitter(Qt.Orientation.Horizontal)

        self.nav_pane = QWidget()
        self.nav_pane.setFixedWidth(240)
        self.nav_pane.setStyleSheet("background: #F3F2F1; border-right: 1px solid #D2D0CE;")
        nav_layout = QVBoxLayout(self.nav_pane)
        nav_hdr = QLabel("NAVIGATION")
        nav_hdr.setStyleSheet("font-weight: bold; color: #2B579A; font-size: 11px; padding: 4px;")
        nav_layout.addWidget(nav_hdr)

        self.nav_search = QLineEdit()
        self.nav_search.setPlaceholderText("Search document...")
        self.nav_search.returnPressed.connect(self._nav_find)
        nav_layout.addWidget(self.nav_search)

        self.outline_list = QListWidget()
        self.outline_list.setStyleSheet("border: none; background: transparent; font-size: 12px;")
        self.outline_list.itemClicked.connect(self._jump_to_heading)
        self.nav_pages_list = QListWidget()
        self.nav_pages_list.itemClicked.connect(self._jump_to_page_item)
        self.nav_results_list = QListWidget()
        self.nav_results_list.itemClicked.connect(self._jump_to_search_result)
        self.nav_tabs = QTabWidget()
        self.nav_tabs.addTab(self.outline_list, "Headings")
        self.nav_tabs.addTab(self.nav_pages_list, "Pages")
        self.nav_tabs.addTab(self.nav_results_list, "Results")
        nav_layout.addWidget(self.nav_tabs)
        self.nav_pane.hide()
        self.splitter.addWidget(self.nav_pane)

        self.cb_ruler.toggled.connect(self.h_ruler.setVisible)
        self.cb_nav.toggled.connect(self.nav_pane.setVisible)

        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setStyleSheet("QScrollArea { background-color: #E6E6E6; border: none; }")
        self.scroll_area.viewport().setStyleSheet("background-color: #E6E6E6;")

        canvas_container = QWidget()
        canvas_container.setStyleSheet("background-color: #E6E6E6;")
        canvas_row = QHBoxLayout(canvas_container)
        canvas_row.setContentsMargins(16, 20, 16, 36)
        canvas_row.setSpacing(6)

        self.v_ruler = VerticalRulerWidget()
        self.v_ruler.hide()
        self.cb_vruler.toggled.connect(self.v_ruler.setVisible)
        self.v_ruler.setVisible(self.cb_vruler.isChecked())
        canvas_row.addWidget(self.v_ruler, 0, Qt.AlignmentFlag.AlignTop)

        page_col = QVBoxLayout()
        page_col.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)

        self.page_frame = PaginatedPageFrame(self.page_width_px, self.page_height_px)
        self.page_inner = QVBoxLayout(self.page_frame)
        self.page_inner.setContentsMargins(self.margin_px, self.margin_px // 2, self.margin_px, self.margin_px // 2)
        self.page_inner.setSpacing(8)

        self.header_edit = QLineEdit()
        self.header_edit.setPlaceholderText("Header (type page header...)")
        self.header_edit.setStyleSheet("""
            QLineEdit {
                background: transparent; border: none; border-bottom: 1px dashed #C8C6C4;
                color: #595959; font-size: 10px; padding: 2px 0;
            }
            QLineEdit:focus { border-bottom: 1px solid #2B579A; color: #252423; }
        """)
        self.page_inner.addWidget(self.header_edit)

        self.columns_container = QWidget()
        self.columns_container.setStyleSheet("background: transparent;")
        self.columns_layout = QHBoxLayout(self.columns_container)
        self.columns_layout.setContentsMargins(0, 0, 0, 0)
        self.columns_layout.setSpacing(18)

        self.editor = self._make_editor_pane()
        self.column_editors: list[QTextEdit] = [self.editor]
        self.columns_layout.addWidget(self.editor, 1)

        self.page_inner.addWidget(self.columns_container, 1)

        self.footer_edit = QLineEdit()
        self.footer_edit.setPlaceholderText("Footer (type page footer or page number...)")
        self.footer_edit.setStyleSheet("""
            QLineEdit {
                background: transparent; border: none; border-top: 1px dashed #C8C6C4;
                color: #595959; font-size: 10px; padding: 2px 0;
            }
            QLineEdit:focus { border-top: 1px solid #2B579A; color: #252423; }
        """)
        self.page_inner.addWidget(self.footer_edit)

        page_col.addWidget(self.page_frame)
        canvas_row.addLayout(page_col, 1)

        apply_paper_shadow(self.page_frame)
        self.hf_banner = HeaderFooterModeBanner(self)
        self.hf_banner.closed.connect(self._exit_header_footer_mode)
        if self.centralWidget() and self.centralWidget().layout():
            self.centralWidget().layout().insertWidget(2, self.hf_banner)
        self.grid_overlay = GridlinesOverlay(self.page_frame)
        self.scroll_area.setWidget(canvas_container)
        self.scroll_area.verticalScrollBar().valueChanged.connect(self._sync_vertical_ruler)
        self.splitter.addWidget(self.scroll_area)
        root_layout.addWidget(self.splitter, 1)

        # Page 1: Word Backstage Overlay
        self.backstage = BackstagePanel(self)

        self.root_stack.addWidget(self.workspace_widget)
        self.root_stack.addWidget(self.backstage)
        self.root_stack.setCurrentIndex(0)

        # Status bar
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.status_bar.setFixedHeight(24)

        self.page_lbl = QPushButton("Page 1 of 1")
        self.page_lbl.setStyleSheet("QPushButton { color: #FFFFFF; background: transparent; border: none; padding: 0 8px; }")
        self.page_lbl.clicked.connect(self.open_go_to_page_dialog)
        self.cols_lbl = QLabel("1 Col")
        self.words_lbl = QPushButton("0 words")
        self.words_lbl.setStyleSheet("QPushButton { color: #FFFFFF; background: transparent; border: none; padding: 0 8px; }")
        self.words_lbl.clicked.connect(self.show_word_count_dialog)
        self.chars_lbl = QLabel("0 characters")
        self.lang_lbl = QLabel("English (United States)")
        self.spelling_lbl = QLabel("✓ Spelling")
        self.accessibility_lbl = QLabel("Accessibility: Good to go")

        self.status_bar.addWidget(self.page_lbl)
        self.status_bar.addWidget(self.cols_lbl)
        self.status_bar.addWidget(self.words_lbl)
        self.status_bar.addWidget(self.chars_lbl)
        self.status_bar.addWidget(self.spelling_lbl)
        self.status_bar.addWidget(self.lang_lbl)
        self.status_bar.addWidget(self.accessibility_lbl)

        zoom_widget = QWidget()
        zl = QHBoxLayout(zoom_widget)
        zl.setContentsMargins(0, 0, 8, 0)
        zl.setSpacing(6)

        focus_btn = QPushButton("📖 Focus")
        focus_btn.setStyleSheet("color: white; background: transparent; border: none; font-size: 11px;")
        focus_btn.clicked.connect(self.toggle_focus_mode)
        zl.addWidget(focus_btn)

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(50, 200)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(110)
        self.zoom_slider.valueChanged.connect(self.set_zoom)
        zl.addWidget(self.zoom_slider)

        self.status_view_group = QButtonGroup(self)
        self.status_view_group.setExclusive(True)
        for mode_svg, mode_tip, mode_fn in [
            ("read_mode", "Read Mode", lambda: self.toggle_focus_mode()),
            ("print_layout", "Print Layout", lambda: self.set_zoom(100)),
            ("web_layout", "Web Layout", lambda: self.toggle_paper_size()),
        ]:
            vb = QToolButton()
            vb.setIcon(fluent_icon(mode_svg, "#FFFFFF", 16))
            vb.setIconSize(QSize(16, 16))
            vb.setToolTip(mode_tip)
            vb.setFixedSize(28, 22)
            vb.setCheckable(True)
            vb.setChecked(mode_svg == "print_layout")
            self.status_view_group.addButton(vb)
            vb.setStyleSheet(
                "QToolButton { background: transparent; color: #FFFFFF; border: 0; padding: 2px; }"
                "QToolButton:hover { background: #3E6DB5; }"
                "QToolButton:checked { background: #185ABD; border-radius: 2px; }"
            )
            vb.clicked.connect(mode_fn)
            self.statusBar().addPermanentWidget(vb)

        z_minus = QToolButton()
        z_minus.setText("−")
        z_minus.setToolTip("Zoom Out")
        z_minus.setStyleSheet("QToolButton { border: none; padding: 0 5px; font-weight: bold; } QToolButton:hover { background: #E1DFDD; }")
        z_minus.clicked.connect(lambda: self.zoom_slider.setValue(max(50, self.zoom_slider.value() - 10)))
        self.statusBar().addPermanentWidget(z_minus)

        z_plus = QToolButton()
        z_plus.setText("+")
        z_plus.setToolTip("Zoom In")
        z_plus.setStyleSheet("QToolButton { border: none; padding: 0 5px; font-weight: bold; } QToolButton:hover { background: #E1DFDD; }")
        z_plus.clicked.connect(lambda: self.zoom_slider.setValue(min(200, self.zoom_slider.value() + 10)))
        self.statusBar().addPermanentWidget(z_plus)

        self.zoom_lbl = QPushButton("100%")
        self.zoom_lbl.setToolTip("Open Zoom dialog")
        self.zoom_lbl.setStyleSheet("QPushButton { color: white; background: transparent; border: none; padding: 0 4px; }")
        self.zoom_lbl.clicked.connect(self.open_zoom_dialog)
        zl.addWidget(self.zoom_lbl)

        self.status_bar.addPermanentWidget(zoom_widget)

    def _on_ribbon_tab_changed(self, idx: int):
        if idx == 0:
            self.open_backstage(0)
        elif idx in (self.table_design_idx, self.table_layout_idx, self.header_footer_idx):
            return
        else:
            self._last_ribbon_idx = idx

    def _set_editing_mode(self, mode: str):
        protected = bool(self.sec_meta.properties.get("restrict_editing"))
        self.editor.setReadOnly(protected or mode == "Viewing")
        self.status_bar.showMessage(f"Mode: {mode}", 2000)

    def _share_document(self):
        if not self.current_file:
            self.status_bar.showMessage("Save the document before sharing.", 2500)
            return
        QApplication.clipboard().setText(str(Path(self.current_file).resolve()))
        self.status_bar.showMessage("Document path copied to the clipboard.", 3000)

    def toggle_ribbon_collapse(self):
        self._ribbon_collapsed = not self._ribbon_collapsed
        self.ribbon.setFixedHeight(34 if self._ribbon_collapsed else 138)
        self.ribbon_toggle_btn.setText("📌" if self._ribbon_collapsed else "^")

    def open_backstage(self, page_idx: int = 0):
        self.backstage.switch_page(page_idx)
        self.status_bar.hide()
        self.root_stack.setCurrentIndex(1)

    def close_backstage(self):
        self.ribbon.blockSignals(True)
        self.ribbon.setCurrentIndex(max(1, self._last_ribbon_idx))
        self.ribbon.blockSignals(False)
        self.root_stack.setCurrentIndex(0)
        self.status_bar.show()
        self.editor.setFocus()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key.Key_Escape and self.root_stack.currentIndex() == 1:
            self.close_backstage()
            return
        if event.key() == Qt.Key.Key_Escape and self._focus_mode:
            self.toggle_focus_mode()
            return
        super().keyPressEvent(event)

    def load_recent_files(self) -> list[str]:
        try:
            if RECENT_FILE.exists():
                items = json.loads(RECENT_FILE.read_text(encoding="utf-8"))
                return [p for p in items if isinstance(p, str)]
        except Exception:
            pass
        return []

    def add_recent_file(self, path: str):
        try:
            AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
            abs_p = str(Path(path).resolve())
            items = [p for p in self.load_recent_files() if p != abs_p]
            items.insert(0, abs_p)
            RECENT_FILE.write_text(json.dumps(items[:12], ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def _build_home_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_clip = RibbonGroup("Clipboard", on_launch=self.toggle_clipboard_dock)
        g_clip.add_widget(ribbon_btn("Paste", "paste", "Paste (Ctrl+V)", large=True, slot=lambda: self.editor.paste()))
        col_clip = QVBoxLayout()
        col_clip.setSpacing(2)
        col_clip.addWidget(ribbon_btn("Cut", "cut", "Cut (Ctrl+X)", slot=lambda: self.editor.cut()))
        col_clip.addWidget(ribbon_btn("Copy", "copy", "Copy (Ctrl+C)", slot=lambda: self.editor.copy()))
        self.btn_fmt_painter = ribbon_btn("Format Painter", "painter", "Format Painter", checkable=True, slot=self.toggle_format_painter)
        col_clip.addWidget(self.btn_fmt_painter)
        g_clip.add_layout(col_clip)
        layout.addWidget(g_clip)
        layout.addWidget(v_sep())

        g_font = RibbonGroup("Font", on_launch=self.open_font_dialog)
        font_col = QVBoxLayout()
        font_col.setSpacing(3)
        f_row1 = QHBoxLayout()
        f_row1.setSpacing(2)
        self.font_combo = QComboBox()
        self.font_combo.addItems(["Carlito", "Calibri", "Liberation Sans", "DejaVu Sans", "Georgia", "JetBrains Mono"])
        self.font_combo.setCurrentText("Calibri")
        self.font_combo.setFixedSize(124, 24)
        self.font_combo.currentTextChanged.connect(self.change_font_family)
        f_row1.addWidget(self.font_combo)

        self.font_size_sb = QSpinBox()
        self.font_size_sb.setRange(6, 144)
        self.font_size_sb.setValue(11)
        self.font_size_sb.setFixedSize(46, 24)
        self.font_size_sb.valueChanged.connect(self.change_font_size)
        f_row1.addWidget(self.font_size_sb)

        f_row1.addWidget(ribbon_btn("", "grow_font", "Increase Font Size", slot=lambda: self.font_size_sb.setValue(min(144, self.font_size_sb.value() + 1))))
        f_row1.addWidget(ribbon_btn("", "shrink_font", "Decrease Font Size", slot=lambda: self.font_size_sb.setValue(max(6, self.font_size_sb.value() - 1))))
        f_row1.addWidget(ribbon_btn("", "change_case", "Change Case", slot=lambda: self.transform_case("title")))
        f_row1.addWidget(ribbon_btn("", "clear_format", "Clear All Formatting", slot=self._clear_all_formatting))
        font_col.addLayout(f_row1)

        f_row2 = QHBoxLayout()
        f_row2.setSpacing(2)
        self.btn_bold = ribbon_btn("", "bold", "Bold (Ctrl+B)", checkable=True, slot=self.toggle_bold)
        self.btn_italic = ribbon_btn("", "italic", "Italic (Ctrl+I)", checkable=True, slot=self.toggle_italic)
        self.btn_underline = ribbon_btn("", "underline", "Underline (Ctrl+U)", checkable=True, slot=self.toggle_underline)
        self.btn_strike = ribbon_btn("", "strikethrough", "Strikethrough", checkable=True, slot=self._toggle_strike)
        self.btn_sub = ribbon_btn("", "subscript", "Subscript", checkable=True, slot=self._toggle_sub)
        self.btn_sup = ribbon_btn("", "superscript", "Superscript", checkable=True, slot=self._toggle_sup)
        for b in (self.btn_bold, self.btn_italic, self.btn_underline, self.btn_strike, self.btn_sub, self.btn_sup):
            f_row2.addWidget(b)
        f_row2.addWidget(ribbon_btn("", "highlight", "Text Highlight Color", slot=self.pick_highlight_color))
        f_row2.addWidget(ribbon_btn("", "fontcolor", "Font Color", slot=self.pick_font_color))
        font_col.addLayout(f_row2)
        g_font.add_layout(font_col)
        layout.addWidget(g_font)
        layout.addWidget(v_sep())

        g_para = RibbonGroup("Paragraph", on_launch=self.open_paragraph_dialog)
        para_col = QVBoxLayout()
        para_col.setSpacing(3)
        p_row1 = QHBoxLayout()
        p_row1.setSpacing(2)
        p_row1.addWidget(ribbon_btn("", "bullets", "Bullets", slot=self.toggle_bullets))
        p_row1.addWidget(ribbon_btn("", "numbering", "Numbering", slot=self.toggle_numbering))
        p_row1.addWidget(ribbon_btn("", "multilist", "Multilevel List", slot=self.toggle_numbering))
        p_row1.addWidget(ribbon_btn("", "indent_dec", "Decrease Indent", slot=lambda: self._nudge_indent(-18.0)))
        p_row1.addWidget(ribbon_btn("", "indent_inc", "Increase Indent", slot=lambda: self._nudge_indent(18.0)))
        p_row1.addWidget(ribbon_btn("", "pilcrow", "Show/Hide Paragraph Marks", checkable=True, slot=self._toggle_pilcrow))
        para_col.addLayout(p_row1)

        p_row2 = QHBoxLayout()
        p_row2.setSpacing(2)
        p_row2.addWidget(ribbon_btn("", "align_left", "Align Left (Ctrl+L)", slot=lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft)))
        p_row2.addWidget(ribbon_btn("", "align_center", "Center (Ctrl+E)", slot=lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignCenter)))
        p_row2.addWidget(ribbon_btn("", "align_right", "Align Right (Ctrl+R)", slot=lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignRight)))
        p_row2.addWidget(ribbon_btn("", "align_justify", "Justify (Ctrl+J)", slot=lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignJustify)))
        p_row2.addWidget(ribbon_btn("", "line_spacing", "Line and Paragraph Spacing", slot=self.open_paragraph_dialog))
        p_row2.addWidget(ribbon_btn("", "shading", "Paragraph Shading", slot=self.pick_highlight_color))
        p_row2.addWidget(ribbon_btn("", "borders", "Borders", slot=self.insert_callout))
        para_col.addLayout(p_row2)
        g_para.add_layout(para_col)
        layout.addWidget(g_para)
        layout.addWidget(v_sep())

        g_styles = RibbonGroup("Styles", on_launch=self.open_font_dialog)
        style_strip = QFrame()
        style_strip.setStyleSheet("QFrame { background: #FFFFFF; border: 1px solid #D2D0CE; border-radius: 3px; }")
        st_l = QHBoxLayout(style_strip)
        st_l.setContentsMargins(4, 3, 4, 3)
        st_l.setSpacing(4)
        for st_name, st_css in [
            ("Normal", "font-size: 11px; color: #252423;"),
            ("No Spacing", "font-size: 10px; color: #323130;"),
            ("Heading 1", "font-size: 13px; font-weight: bold; color: #2B579A;"),
            ("Heading 2", "font-size: 12px; font-weight: bold; color: #2F5496;"),
            ("Title", "font-size: 14px; font-weight: 300; color: #1F3763;"),
        ]:
            card = QToolButton()
            card.setText(f"AaBbCc\n{st_name}")
            card.setFixedSize(72, 54)
            card.setCursor(Qt.CursorShape.PointingHandCursor)
            card.setStyleSheet(
                f"QToolButton {{ background: #FAFAFA; border: 1px solid #E1DFDD; border-radius: 2px; {st_css} }}"
                f"QToolButton:hover {{ background: #EDF4FC; border: 1px solid #2B579A; }}"
            )
            card.clicked.connect(lambda _, s=st_name: self.apply_named_style(s))
            st_l.addWidget(card)
        g_styles.add_widget(style_strip)
        layout.addWidget(g_styles)
        layout.addWidget(v_sep())

        g_edit = RibbonGroup("Editing")
        ed_col = QVBoxLayout()
        ed_col.setSpacing(2)
        ed_col.addWidget(ribbon_btn("Find", "find", "Find (Ctrl+F)", slot=self.show_navigation_pane))
        ed_col.addWidget(ribbon_btn("Replace", "replace", "Replace (Ctrl+H)", slot=self.open_find_replace))
        ed_col.addWidget(ribbon_btn("Select", "select", "Select All (Ctrl+A)", slot=lambda: self.editor.selectAll()))
        g_edit.add_layout(ed_col)
        layout.addWidget(g_edit)
        layout.addStretch()
        return tab

    def _build_insert_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_pages = RibbonGroup("Pages")
        g_pages.add_widget(ribbon_btn("Cover\nPage", "cover_page", "Insert Formatted Cover Page", large=True, slot=self._insert_cover_page))
        g_pages.add_widget(ribbon_btn("Blank\nPage", "blank_page", "Insert Blank Page", large=True, slot=self.insert_page_break))
        g_pages.add_widget(ribbon_btn("Page\nBreak", "page_break", "Insert Page Break (Ctrl+Enter)", large=True, slot=self.insert_page_break))
        layout.addWidget(g_pages)
        layout.addWidget(v_sep())

        g_tbl = RibbonGroup("Tables")
        g_tbl.add_widget(ribbon_btn("Table", "table", "Insert Table", large=True, slot=self.insert_table_dialog))
        layout.addWidget(g_tbl)
        layout.addWidget(v_sep())

        g_ill = RibbonGroup("Illustrations")
        g_ill.add_widget(ribbon_btn("Pictures", "picture", "Insert Picture from Disk", large=True, slot=self.insert_image))
        g_ill.add_widget(ribbon_btn("Shapes", "shapes", "Insert Callout Box", large=True, slot=self.insert_callout))
        g_ill.add_widget(ribbon_btn("SmartArt", "smartart", "Insert Architecture Block", large=True, slot=self.insert_callout))
        g_ill.add_widget(ribbon_btn("Chart", "chart", "Insert Data Chart", large=True, slot=self.open_chart_dialog))
        layout.addWidget(g_ill)
        layout.addWidget(v_sep())

        g_hf = RibbonGroup("Header & Footer")
        g_hf.add_widget(ribbon_btn("Header", "header", "Edit Header", large=True, slot=self.focus_header))
        g_hf.add_widget(ribbon_btn("Footer", "footer", "Edit Footer", large=True, slot=self.focus_footer))
        g_hf.add_widget(ribbon_btn("Page\nNumber", "page_num", "Insert Page Number", large=True, slot=self.insert_page_number))
        layout.addWidget(g_hf)
        layout.addWidget(v_sep())

        g_txt = RibbonGroup("Text")
        g_txt.add_widget(ribbon_btn("Text\nBox", "callout", "Insert Text Box", large=True, slot=self.insert_callout))
        g_txt.add_widget(ribbon_btn("Link", "link", "Insert Hyperlink (Ctrl+K)", large=True, slot=self.insert_hyperlink))
        g_txt.add_widget(ribbon_btn("Date &\nTime", "date", "Insert Current Date & Time", large=True, slot=self.insert_datetime))
        layout.addWidget(g_txt)
        layout.addWidget(v_sep())

        g_sym = RibbonGroup("Symbols")
        g_sym.add_widget(ribbon_btn("Equation", "equation", "Open Equation Editor", large=True, slot=self.open_equation_dialog))
        g_sym.add_widget(ribbon_btn("Symbol", "symbol", "Insert Special Symbol", large=True, slot=self.insert_symbol))
        layout.addWidget(g_sym)
        layout.addStretch()
        return tab

    def _build_design_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_fmt = RibbonGroup("Document Formatting")
        strip = QFrame()
        strip.setStyleSheet("QFrame { background: #FFFFFF; border: 1px solid #D2D0CE; border-radius: 3px; }")
        sl = QHBoxLayout(strip)
        sl.setContentsMargins(4, 3, 4, 3)
        sl.setSpacing(5)
        for tname, colors in [
            ("Office", ("#2B579A", "#217346", "#D24726")),
            ("Facet", ("#217346", "#70AD47", "#A5A5A5")),
            ("Integral", ("#1F4E79", "#5B9BD5", "#ED7D31")),
            ("Ion", ("#80397B", "#4BACC6", "#F79646")),
            ("Slice", ("#D24726", "#FFC000", "#70AD47")),
            ("Minimalist", ("#323130", "#8A8886", "#C8C6C4")),
        ]:
            accent, heading_color, third_color = colors
            card = QPushButton()
            card.setFixedSize(84, 64)
            card.setCursor(Qt.CursorShape.PointingHandCursor)
            card.setStyleSheet(
                "QPushButton { background: #FFFFFF; border: 1px solid #D2D0CE; border-radius: 2px; padding: 2px; }"
                "QPushButton:hover { background: #EDF4FC; border: 1px solid #2B579A; }"
            )
            card_layout = QVBoxLayout(card)
            card_layout.setContentsMargins(4, 3, 4, 3)
            card_layout.setSpacing(1)
            title_label = QLabel("Title")
            title_label.setStyleSheet(f"color: {accent}; font-size: 9px; font-weight: bold; background: transparent;")
            heading_label = QLabel("Heading")
            heading_label.setStyleSheet(f"color: {heading_color}; font-size: 9px; background: transparent;")
            palette = QWidget()
            palette_layout = QHBoxLayout(palette)
            palette_layout.setContentsMargins(0, 0, 0, 0)
            palette_layout.setSpacing(0)
            for color in (accent, heading_color, third_color):
                swatch = QLabel()
                swatch.setFixedHeight(5)
                swatch.setStyleSheet(f"background: {color};")
                palette_layout.addWidget(swatch)
            card_layout.addWidget(title_label)
            card_layout.addWidget(heading_label)
            card_layout.addWidget(palette)
            card.clicked.connect(lambda _, n=tname: self.apply_document_theme(n))
            sl.addWidget(card)
        g_fmt.add_widget(strip)
        layout.addWidget(g_fmt)
        layout.addWidget(v_sep())

        g_options = RibbonGroup("Themes")
        for label, icon, tip, action in [
            ("Colors", "fontcolor", "Choose a document color theme", self._choose_document_colors),
            ("Fonts", "font", "Choose document fonts", self.open_font_dialog),
            ("Paragraph\nSpacing", "line_spacing", "Adjust paragraph spacing", self.open_paragraph_dialog),
            ("Set as\nDefault", "save", "Save the current document style as default", self._set_default_document_style),
        ]:
            g_options.add_widget(ribbon_btn(label, icon, tip, large=True, slot=action))
        layout.addWidget(g_options)
        layout.addWidget(v_sep())

        g_bg = RibbonGroup("Page Background")
        g_bg.add_widget(ribbon_btn("Watermark", "watermark", "Configure Page Watermark", large=True, slot=self.open_page_design_dialog))
        g_bg.add_widget(ribbon_btn("Page\nColor", "page_color", "Change Page Background Color", large=True, slot=self.pick_page_color))
        g_bg.add_widget(ribbon_btn("Page\nBorders", "page_border", "Configure Page Borders", large=True, slot=self.open_page_design_dialog))
        layout.addWidget(g_bg)
        layout.addStretch()
        return tab

    def _build_layout_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_page = RibbonGroup("Page Setup", on_launch=self.open_page_setup_dialog)
        g_page.add_widget(ribbon_btn("Margins", "margins", "Configure Page Margins", large=True, slot=self.open_page_setup_dialog))
        g_page.add_widget(ribbon_btn("Orientation", "orientation", "Portrait / Landscape Orientation", large=True, slot=self.open_page_setup_dialog))
        g_page.add_widget(ribbon_btn("Size", "blank_page", "A4 / Letter Paper Size", large=True, slot=self.toggle_paper_size))
        g_page.add_widget(ribbon_btn("Columns", "columns", "Cycle 1, 2, or 3 Columns (Ctrl+Shift+M)", large=True, slot=self.toggle_columns))
        g_page.add_widget(ribbon_btn("Breaks", "page_break", "Insert Page Break", large=True, slot=self.insert_page_break))
        layout.addWidget(g_page)
        layout.addWidget(v_sep())

        g_pbox = RibbonGroup("Paragraph", on_launch=self.open_paragraph_dialog)
        p_grid = QHBoxLayout()
        p_grid.setSpacing(8)

        ind_col = QVBoxLayout()
        ind_col.setSpacing(2)
        ind_col.addWidget(QLabel("Indent"))
        r_il = QHBoxLayout()
        r_il.addWidget(QLabel("Left:"))
        sb_il = QDoubleSpinBox()
        sb_il.setRange(0.0, 4.0)
        sb_il.setSingleStep(0.1)
        sb_il.setSuffix('"')
        sb_il.setFixedSize(68, 24)
        sb_il.valueChanged.connect(lambda v: self._set_para_indent_in(left_in=v))
        r_il.addWidget(sb_il)
        ind_col.addLayout(r_il)

        r_ir = QHBoxLayout()
        r_ir.addWidget(QLabel("Right:"))
        sb_ir = QDoubleSpinBox()
        sb_ir.setRange(0.0, 4.0)
        sb_ir.setSingleStep(0.1)
        sb_ir.setSuffix('"')
        sb_ir.setFixedSize(68, 24)
        sb_ir.valueChanged.connect(lambda v: self._set_para_indent_in(right_in=v))
        r_ir.addWidget(sb_ir)
        ind_col.addLayout(r_ir)
        p_grid.addLayout(ind_col)

        sp_col = QVBoxLayout()
        sp_col.setSpacing(2)
        sp_col.addWidget(QLabel("Spacing"))
        r_sb = QHBoxLayout()
        r_sb.addWidget(QLabel("Before:"))
        sb_bef = QSpinBox()
        sb_bef.setRange(0, 72)
        sb_bef.setSuffix(" pt")
        sb_bef.setFixedSize(68, 24)
        sb_bef.valueChanged.connect(lambda v: self._set_para_spacing_pt(before_pt=v))
        r_sb.addWidget(sb_bef)
        sp_col.addLayout(r_sb)

        r_sa = QHBoxLayout()
        r_sa.addWidget(QLabel("After:"))
        sb_aft = QSpinBox()
        sb_aft.setRange(0, 72)
        sb_aft.setValue(8)
        sb_aft.setSuffix(" pt")
        sb_aft.setFixedSize(68, 24)
        sb_aft.valueChanged.connect(lambda v: self._set_para_spacing_pt(after_pt=v))
        r_sa.addWidget(sb_aft)
        sp_col.addLayout(r_sa)
        p_grid.addLayout(sp_col)

        g_pbox.add_layout(p_grid)
        for spin in (*g_pbox.findChildren(QDoubleSpinBox), *g_pbox.findChildren(QSpinBox)):
            spin.setStyleSheet(
                "QDoubleSpinBox, QSpinBox { background: #FFFFFF; color: #252423; border: 1px solid #8A8886; "
                "border-radius: 2px; height: 24px; min-width: 68px; }"
            )
        for label in g_pbox.findChildren(QLabel):
            label.setStyleSheet("color: #252423; font-size: 11px;")
        layout.addWidget(g_pbox)
        layout.addStretch()
        return tab

    def _build_references_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_toc = RibbonGroup("Table of Contents")
        g_toc.add_widget(ribbon_btn("Table of\nContents", "toc", "Insert Auto Table of Contents", large=True, slot=self.insert_toc))
        toc_col = QVBoxLayout()
        toc_col.setSpacing(2)
        toc_col.addWidget(ribbon_btn("Add Text", "align_left", "Include Heading in TOC", slot=lambda: self.apply_named_style("Heading 1")))
        toc_col.addWidget(ribbon_btn("Update Table", "redo", "Refresh Table of Contents", slot=self.insert_toc))
        g_toc.add_layout(toc_col)
        layout.addWidget(g_toc)
        layout.addWidget(v_sep())

        g_fn = RibbonGroup("Footnotes")
        g_fn.add_widget(ribbon_btn("Insert\nFootnote", "footnote", "Insert Footnote at Bottom of Page", large=True, slot=self.insert_footnote))
        fn_col = QVBoxLayout()
        fn_col.setSpacing(2)
        fn_col.addWidget(ribbon_btn("Insert Endnote", "footnote", "Insert Endnote", slot=self.insert_footnote))
        fn_col.addWidget(ribbon_btn("Next Footnote", "find", "Jump to Next Footnote", slot=self.insert_footnote))
        g_fn.add_layout(fn_col)
        layout.addWidget(g_fn)
        layout.addWidget(v_sep())

        g_cit = RibbonGroup("Citations & Bibliography")
        g_cit.add_widget(ribbon_btn("Insert\nCitation", "citation", "Insert Citation (APA/MLA/Chicago/IEEE)", large=True, slot=self.open_citations_dialog))
        cit_col = QVBoxLayout()
        cit_col.setSpacing(2)
        cit_col.addWidget(ribbon_btn("Manage Sources", "thesaurus", "Manage Bibliography Sources", slot=self.open_citations_dialog))
        cit_col.addWidget(ribbon_btn("Bibliography", "toc", "Insert Formatted Bibliography", slot=self.open_citations_dialog))
        g_cit.add_layout(cit_col)
        layout.addWidget(g_cit)
        layout.addStretch()
        return tab

    def _build_review_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_proof = RibbonGroup("Proofing")
        g_proof.add_widget(ribbon_btn("Spelling &\nGrammar", "spelling", "Check Document Spelling & Grammar", large=True, slot=self.show_word_count_dialog))
        pr_col = QVBoxLayout()
        pr_col.setSpacing(2)
        pr_col.addWidget(ribbon_btn("Thesaurus", "thesaurus", "Look Up Synonyms", slot=self.open_find_replace))
        pr_col.addWidget(ribbon_btn("Word Count", "toc", "Document Statistics", slot=self.show_word_count_dialog))
        g_proof.add_layout(pr_col)
        layout.addWidget(g_proof)
        layout.addWidget(v_sep())

        g_sp = RibbonGroup("Speech")
        g_sp.add_widget(ribbon_btn("Read\nAloud", "focus", "Speak Text Aloud via TTS", large=True, slot=lambda: read_aloud_text(self.editor.textCursor().selectedText() or self.editor.toPlainText())))
        layout.addWidget(g_sp)
        layout.addWidget(v_sep())

        g_com = RibbonGroup("Comments")
        g_com.add_widget(ribbon_btn("New\nComment", "comment", "Add Margin Comment", large=True, slot=self.toggle_comments_dock))
        g_com.add_widget(ribbon_btn("Show\nComments", "callout", "Toggle Comments Pane", large=True, slot=self.toggle_comments_dock))
        layout.addWidget(g_com)
        layout.addWidget(v_sep())

        g_trk = RibbonGroup("Tracking & Changes")
        g_trk.add_widget(ribbon_btn("Track\nChanges", "track_changes", "Toggle Track Changes", large=True, checkable=True, slot=self.toggle_track_changes))
        chg_col = QVBoxLayout()
        chg_col.setSpacing(2)
        chg_col.addWidget(ribbon_btn("Accept", "accept", "Accept Tracked Change", slot=self.accept_tracked_change))
        chg_col.addWidget(ribbon_btn("Reject", "reject", "Reject Tracked Change", slot=self.reject_tracked_change))
        g_trk.add_layout(chg_col)
        layout.addWidget(g_trk)
        layout.addStretch()
        return tab

    def _build_view_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_views = RibbonGroup("Views")
        g_views.add_widget(ribbon_btn("Read\nMode", "read_mode", "Distraction-Free Read Mode", large=True, slot=self.toggle_focus_mode))
        b_pl = ribbon_btn("Print\nLayout", "print_layout", "Standard Print Layout", large=True, checkable=True, slot=lambda: self.set_zoom(100))
        b_pl.setChecked(True)
        g_views.add_widget(b_pl)
        g_views.add_widget(ribbon_btn("Web\nLayout", "web_layout", "Wide Web Layout", large=True, slot=self.toggle_paper_size))
        self.btn_split_view = ribbon_btn("Split", "columns", "Split the document editor into two synchronized views", large=True, checkable=True, slot=self.toggle_split_view)
        g_views.add_widget(self.btn_split_view)
        layout.addWidget(g_views)
        layout.addWidget(v_sep())

        g_imm = RibbonGroup("Immersive")
        g_imm.add_widget(ribbon_btn("Focus\nMode", "focus", "Toggle Fullscreen Focus Mode", large=True, slot=self.toggle_focus_mode))
        g_imm.add_widget(ribbon_btn("Dark\nCanvas", "dark_mode", "Toggle Dark Canvas Theme", large=True, slot=self.toggle_dark_canvas))
        layout.addWidget(g_imm)
        layout.addWidget(v_sep())

        g_show = RibbonGroup("Show")
        show_col = QVBoxLayout()
        show_col.setSpacing(2)
        chk_r = QCheckBox("Ruler")
        self.cb_ruler = chk_r
        chk_r.setChecked(True)
        chk_r.toggled.connect(lambda v: self.h_ruler.setVisible(v))
        chk_vr = QCheckBox("Vertical Ruler")
        self.cb_vruler = chk_vr
        chk_vr.setChecked(True)
        chk_vr.toggled.connect(lambda v: self.v_ruler.setVisible(v))
        chk_g = QCheckBox("Gridlines")
        self.cb_grid = chk_g
        chk_g.toggled.connect(lambda _: self.toggle_gridlines_overlay())
        chk_n = QCheckBox("Navigation Pane")
        self.cb_nav = chk_n
        for c in (chk_r, chk_vr, chk_g, chk_n):
            show_col.addWidget(c)
        g_show.add_layout(show_col)
        layout.addWidget(g_show)
        layout.addWidget(v_sep())

        g_zoom = RibbonGroup("Zoom")
        g_zoom.add_widget(ribbon_btn("100%", "one_page", "Reset Zoom to 100%", large=True, slot=lambda: self.zoom_slider.setValue(100)))
        g_zoom.add_widget(ribbon_btn("Page\nWidth", "align_justify", "Fit Page Width", large=True, slot=lambda: self.zoom_slider.setValue(115)))
        layout.addWidget(g_zoom)
        layout.addStretch()
        return tab

    def _build_table_tools_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(10, 2, 10, 2)
        layout.setSpacing(6)

        g_rc = RibbonGroup("Rows & Columns")
        g_rc.add_widget(ribbon_btn("Insert Above", "", "Insert Row Above Cursor", large=True, slot=lambda: self.table_insert_row(above=True), svg_name="row_above"))
        g_rc.add_widget(ribbon_btn("Insert Below", "", "Insert Row Below Cursor", large=True, slot=lambda: self.table_insert_row(above=False), svg_name="row_below"))
        g_rc.add_widget(ribbon_btn("Insert Left", "", "Insert Column Left of Cursor", large=True, slot=lambda: self.table_insert_col(left=True), svg_name="col_left"))
        g_rc.add_widget(ribbon_btn("Insert Right", "", "Insert Column Right of Cursor", large=True, slot=lambda: self.table_insert_col(left=False), svg_name="col_right"))
        layout.addWidget(g_rc)
        layout.addWidget(v_sep())

        g_del = RibbonGroup("Delete")
        del_col = QVBoxLayout()
        del_col.setSpacing(4)
        del_col.addWidget(ribbon_btn("Delete Row", "", "Delete Current Table Row", slot=self.table_delete_row, svg_name="trash"))
        row_dc = QHBoxLayout()
        row_dc.setSpacing(4)
        row_dc.addWidget(ribbon_btn("Delete Col", "", "Delete Current Table Column", slot=self.table_delete_col, svg_name="trash"))
        row_dc.addWidget(ribbon_btn("Delete Table", "✖", "Remove Entire Table", slot=self.table_delete_entire))
        del_col.addLayout(row_dc)
        g_del.add_layout(del_col)
        layout.addWidget(g_del)
        layout.addWidget(v_sep())

        g_style = RibbonGroup("Cell Shading & Style")
        g_style.add_widget(ribbon_btn("Cell Shading", "", "Fill Selected Table Cells with Color", large=True, slot=self.table_shade_cells, svg_name="shading"))
        g_style.add_widget(ribbon_btn("Header Row", "", "Style Top Row as Table Header", large=True, slot=self.table_style_header_row, svg_name="table"))
        layout.addWidget(g_style)

        layout.addStretch()
        return tab

    def _build_table_design_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(5)

        styles = RibbonGroup("Table Styles")
        for label, color in (("Blue", "#2B579A"), ("Green", "#217346"), ("Orange", "#D24726")):
            button = QPushButton(label)
            button.setStyleSheet(
                f"QPushButton {{ color: {color}; border: 1px solid {color}; padding: 8px; }}"
                f"QPushButton:hover {{ background: {color}; color: white; }}"
            )
            button.clicked.connect(lambda _, c=color: self.apply_table_accent(c))
            styles.add_widget(button)
        layout.addWidget(styles)
        layout.addWidget(v_sep())
        options = RibbonGroup("Table Style Options")
        options.add_widget(ribbon_btn("Header Row", "table", "Format the first row as a header", slot=self.table_style_header_row))
        options.add_widget(ribbon_btn("Cell Shading", "shading", "Shade selected cells", slot=self.table_shade_cells))
        layout.addWidget(options)
        layout.addStretch()
        return tab

    def _build_header_footer_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(5)
        group = RibbonGroup("Header & Footer")
        group.add_widget(ribbon_btn("Header", "header", "Edit the document header", large=True, slot=self.focus_header))
        group.add_widget(ribbon_btn("Footer", "footer", "Edit the document footer", large=True, slot=self.focus_footer))
        group.add_widget(ribbon_btn("Page Number", "page_num", "Insert page number in footer", large=True, slot=self.insert_page_number))
        group.add_widget(ribbon_btn("Close", "reject", "Close Header and Footer", large=True, slot=self._exit_header_footer_mode))
        layout.addWidget(group)
        layout.addStretch()
        return tab

    def apply_table_accent(self, color: str):
        table, cell = self._current_table_and_cell()
        if table is None or cell is None:
            self.status_bar.showMessage("Place the cursor inside a table first.", 2500)
            return
        cell_format = cell.format()
        cell_format.setBackground(QBrush(QColor(color)))
        cell.setFormat(cell_format)

    def _current_table_and_cell(self):
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return None, None
        return tbl, tbl.cellAt(cur)

    def table_insert_row(self, above: bool = False):
        tbl, cell = self._current_table_and_cell()
        if tbl is None or cell is None:
            return
        idx = cell.row() if above else cell.row() + 1
        tbl.insertRows(idx, 1)

    def table_insert_col(self, left: bool = False):
        tbl, cell = self._current_table_and_cell()
        if tbl is None or cell is None:
            return
        idx = cell.column() if left else cell.column() + 1
        tbl.insertColumns(idx, 1)

    def table_delete_row(self):
        tbl, cell = self._current_table_and_cell()
        if tbl is None or cell is None:
            return
        if tbl.rows() <= 1:
            self.table_delete_entire()
        else:
            tbl.removeRows(cell.row(), 1)

    def table_delete_col(self):
        tbl, cell = self._current_table_and_cell()
        if tbl is None or cell is None:
            return
        if tbl.columns() <= 1:
            self.table_delete_entire()
        else:
            tbl.removeColumns(cell.column(), 1)

    def table_delete_entire(self):
        tbl, _ = self._current_table_and_cell()
        if tbl is None:
            return
        start = tbl.firstCursorPosition().position() - 1
        end = tbl.lastCursorPosition().position() + 1
        cur = self.editor.textCursor()
        cur.setPosition(max(0, start))
        cur.setPosition(min(self.editor.document().characterCount() - 1, end), QTextCursor.MoveMode.KeepAnchor)
        cur.removeSelectedText()
        self._sync_toolbar_state()

    def table_shade_cells(self):
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return
        col = QColorDialog.getColor(QColor("#F3F9FD"), self, "Select Cell Shading Color")
        if not col.isValid():
            return
        cell_fmt = QTextTableCellFormat()
        cell_fmt.setBackground(QBrush(col))
        if cur.hasTableSelection():
            r0, nr, c0, nc = cur.selectedTableCells()
            for r in range(r0, r0 + nr):
                for c in range(c0, c0 + nc):
                    tbl.cellAt(r, c).setFormat(cell_fmt)
        else:
            tbl.cellAt(cur).setFormat(cell_fmt)

    def table_style_header_row(self):
        tbl, _ = self._current_table_and_cell()
        if tbl is None:
            return
        hdr_bg = QTextTableCellFormat()
        hdr_bg.setBackground(QBrush(QColor("#2B579A")))
        txt_fmt = QTextCharFormat()
        txt_fmt.setForeground(QBrush(QColor("#FFFFFF")))
        txt_fmt.setFontWeight(QFont.Weight.Bold)
        for c in range(tbl.columns()):
            cell = tbl.cellAt(0, c)
            cell.setFormat(hdr_bg)
            ccur = cell.firstCursorPosition()
            ccur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
            ccur.mergeCharFormat(txt_fmt)

    def toggle_format_painter(self):
        if not self._format_painter_armed:
            self._copied_format = QTextCharFormat(self.editor.currentCharFormat())
            self._copied_block_format = QTextBlockFormat(self.editor.textCursor().blockFormat())
            self._format_painter_armed = True
            self.btn_fmt_painter.setChecked(True)
            self.status_bar.showMessage("Format copied — select text to apply it", 3000)
        else:
            self._apply_copied_format_to_selection()

    def _apply_copied_format_to_selection(self):
        cursor = self.editor.textCursor()
        if (
            not self._format_painter_armed
            or not cursor.hasSelection()
            or self._copied_format is None
            or self._copied_block_format is None
        ):
            return
        cursor.mergeCharFormat(self._copied_format)
        cursor.mergeBlockFormat(self._copied_block_format)
        self.editor.setTextCursor(cursor)
        self._copied_format = None
        self._copied_block_format = None
        self._format_painter_armed = False
        self.btn_fmt_painter.setChecked(False)
        self.status_bar.showMessage("Format applied", 2000)

    def apply_theme_accent(self, hex_color: str):
        fmt = QTextCharFormat()
        fmt.setForeground(QBrush(QColor(hex_color)))
        self._merge_format(fmt)
        self.status_bar.showMessage(f"Applied accent {hex_color}", 2500)

    def cycle_columns(self):
        self.set_column_count(1 if self.column_count >= 3 else self.column_count + 1)
        self.status_bar.showMessage(f"Layout set to {self.column_count} column(s)", 2500)

    def set_column_count(self, count: int):
        count = max(1, min(3, count))
        if self._split_view_enabled:
            self.toggle_split_view(False)
        current_html = self.editor.toHtml()
        self.column_count = count
        self.cols_lbl.setText(f"{count} Col" if count == 1 else f"{count} Cols")

        while self.columns_layout.count():
            item = self.columns_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()

        self.column_editors = []
        for idx in range(count):
            pane = self._make_editor_pane()
            if idx == 0:
                self.editor = pane
                self._syncing_columns = True
                pane.setHtml(current_html)
                self._syncing_columns = False
            else:
                pane.setPlaceholderText(f"Column {idx + 1}...")
                pane.textChanged.connect(self._on_text_changed)
            self.column_editors.append(pane)
            self.columns_layout.addWidget(pane, 1)

        self._on_text_changed()

    def _sync_from_secondary_column(self):
        if self._syncing_columns:
            return
        sender = self.sender()
        if isinstance(sender, QTextEdit) and sender is not self.editor:
            extra_txt = sender.toPlainText().strip()
            if extra_txt:
                self._syncing_columns = True
                cur = self.editor.textCursor()
                cur.movePosition(QTextCursor.MoveOperation.End)
                cur.insertText("\n" + extra_txt)
                sender.clear()
                self._syncing_columns = False
                self._on_text_changed()

    def _setup_autosave(self):
        AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
        self.autosave_timer = QTimer(self)
        self.autosave_timer.timeout.connect(self.write_autosave_draft)
        self.autosave_timer.start(900000)
        if AUTOSAVE_FILE.exists():
            self.recover_autosave_draft(manual=False)

    def set_auto_save_enabled(self, enabled: bool):
        if enabled:
            self.autosave_timer.start(900000)
        else:
            self.autosave_timer.stop()

    def recover_autosave_draft(self, manual: bool = False):
        if not AUTOSAVE_FILE.exists():
            if manual:
                QMessageBox.information(self, "Draft Recovery", "No saved automatic draft was found.")
            return
        try:
            data = json.loads(AUTOSAVE_FILE.read_text(encoding="utf-8"))
            plain = (data.get("plain") or "").strip()
            if not plain:
                if manual:
                    QMessageBox.information(self, "Draft Recovery", "The saved draft is empty.")
                return
            ts = data.get("saved_at", "previous session")
            reply = QMessageBox.question(
                self,
                "Recover Unsaved Draft",
                f"Found an automatic draft saved at {ts}. Restore it?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes
            )
            if reply == QMessageBox.StandardButton.Yes:
                self.editor.setHtml(data.get("html") or "")
                self.header_edit.setText(data.get("header") or "")
                self.footer_edit.setText(data.get("footer") or "")
                if data.get("columns") in (1, 2, 3) and data.get("columns") != self.column_count:
                    self.set_column_count(data["columns"])
                self._refresh_outline()
                self.status_bar.showMessage(f"Recovered draft from {ts}", 3500)
            elif not manual:
                self._clear_autosave_draft()
        except Exception:
            if manual:
                QMessageBox.warning(self, "Draft Recovery", "Could not read the saved draft file.")

    def write_autosave_draft(self):
        plain = self.editor.toPlainText().strip()
        hdr = self.header_edit.text().strip()
        ftr = (
            self.footer_edit.text().strip()
            .replace("{PAGE}", str(self._current_page()))
            .replace("{NUMPAGES}", str(self._total_pages()))
        )
        if not plain and not hdr and not ftr:
            return
        try:
            AUTOSAVE_DIR.mkdir(parents=True, exist_ok=True)
            payload = {
                "saved_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "current_file": self.current_file,
                "html": self.editor.toHtml(),
                "plain": plain,
                "header": hdr,
                "footer": ftr,
                "columns": self.column_count,
            }
            AUTOSAVE_FILE.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def _clear_autosave_draft(self):
        try:
            if AUTOSAVE_FILE.exists():
                AUTOSAVE_FILE.unlink()
        except Exception:
            pass

    def focus_header(self):
        self._enter_header_footer_mode()
        self.header_edit.setFocus()
        self.header_edit.selectAll()

    def focus_footer(self):
        self.footer_edit.setFocus()
        self.footer_edit.selectAll()

    def insert_page_number_to_footer(self):
        self.footer_edit.setText("Page {PAGE} of {NUMPAGES}")
        self._refresh_footer_tokens()
        self.focus_footer()

    def _refresh_footer_tokens(self):
        txt = self.footer_edit.text()
        if "{PAGE}" in txt or "{NUMPAGES}" in txt:
            rendered = txt.replace("{PAGE}", str(self._current_page())).replace("{NUMPAGES}", str(self._total_pages()))
            self.footer_edit.setToolTip(f"Rendered: {rendered}")

    def _total_pages(self) -> int:
        usable_h = max(200, self.page_height_px - (2 * self.margin_px))
        doc_h = max(0, int(self.editor.document().size().height()))
        effective_h = doc_h // self.column_count if self.column_count > 1 else doc_h
        return max(1, ((max(1, effective_h) - 1) // usable_h) + 1)

    def _current_page(self) -> int:
        usable_h = max(200, self.page_height_px - (2 * self.margin_px))
        rect = self.editor.cursorRect()
        return max(1, min(self._total_pages(), (max(0, rect.y()) // usable_h) + 1))

    def _merge_format(self, fmt: QTextCharFormat):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)

    def set_font_family(self, family: str):
        fmt = QTextCharFormat()
        fmt.setFontFamily(family)
        self._merge_format(fmt)

    def set_font_size(self, size: int):
        fmt = QTextCharFormat()
        fmt.setFontPointSize(float(size))
        self._merge_format(fmt)

    def toggle_bold(self):
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Bold if self.btn_bold.isChecked() else QFont.Weight.Normal)
        self._merge_format(fmt)

    def toggle_italic(self):
        fmt = QTextCharFormat()
        fmt.setFontItalic(self.btn_italic.isChecked())
        self._merge_format(fmt)

    def toggle_underline(self):
        fmt = QTextCharFormat()
        fmt.setFontUnderline(self.btn_underline.isChecked())
        self._merge_format(fmt)

    def toggle_strike(self):
        fmt = QTextCharFormat()
        fmt.setFontStrikeOut(self.btn_strike.isChecked())
        self._merge_format(fmt)

    def toggle_subscript(self):
        fmt = QTextCharFormat()
        fmt.setVerticalAlignment(
            QTextCharFormat.VerticalAlignment.AlignSubScript
            if self.btn_sub.isChecked() else QTextCharFormat.VerticalAlignment.AlignNormal
        )
        self.btn_sup.setChecked(False)
        self._merge_format(fmt)

    def toggle_superscript(self):
        fmt = QTextCharFormat()
        fmt.setVerticalAlignment(
            QTextCharFormat.VerticalAlignment.AlignSuperScript
            if self.btn_sup.isChecked() else QTextCharFormat.VerticalAlignment.AlignNormal
        )
        self.btn_sub.setChecked(False)
        self._merge_format(fmt)

    def clear_formatting(self):
        fmt = QTextCharFormat()
        fmt.setFont(QFont("Calibri", 11))
        fmt.setForeground(QBrush(QColor("#000000")))
        fmt.setBackground(QBrush(Qt.GlobalColor.transparent))
        self._merge_format(fmt)

    def pick_font_color(self):
        col = QColorDialog.getColor(QColor("#2B579A"), self, "Select Font Color")
        if col.isValid():
            fmt = QTextCharFormat()
            fmt.setForeground(QBrush(col))
            self._merge_format(fmt)

    def pick_highlight_color(self):
        col = QColorDialog.getColor(QColor("#FFF100"), self, "Select Highlight Color")
        if col.isValid():
            fmt = QTextCharFormat()
            fmt.setBackground(QBrush(col))
            self._merge_format(fmt)

    def pick_paragraph_bg(self):
        col = QColorDialog.getColor(QColor("#F3F2F1"), self, "Paragraph Shading")
        if col.isValid():
            cursor = self.editor.textCursor()
            bfmt = cursor.blockFormat()
            bfmt.setBackground(QBrush(col))
            cursor.setBlockFormat(bfmt)

    def toggle_list(self, style: QTextListFormat.Style):
        cursor = self.editor.textCursor()
        current = cursor.currentList()
        if current is not None and current.format().style() == style:
            bfmt = QTextBlockFormat()
            bfmt.setIndent(0)
            cursor.setBlockFormat(bfmt)
            return
        lfmt = QTextListFormat()
        lfmt.setStyle(style)
        cursor.createList(lfmt)

    def change_indent(self, delta: int):
        cursor = self.editor.textCursor()
        bfmt = cursor.blockFormat()
        bfmt.setIndent(max(0, bfmt.indent() + delta))
        cursor.setBlockFormat(bfmt)

    def pick_line_spacing(self):
        items = ["1.0 (Single)", "1.15 (Word Default)", "1.5", "2.0 (Double)"]
        choice, ok = QInputDialog.getItem(self, "Line Spacing", "Select line height:", items, 1, False)
        if ok and choice:
            val = float(choice.split()[0]) * 100
            cursor = self.editor.textCursor()
            bfmt = cursor.blockFormat()
            bfmt.setLineHeight(val, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
            cursor.setBlockFormat(bfmt)

    def apply_style(self, name: str, size: int, bold: bool, color_hex: str):
        cursor = self.editor.textCursor()
        cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
        fmt = QTextCharFormat()
        fmt.setFontFamily("Calibri")
        fmt.setFontPointSize(float(size))
        fmt.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
        fmt.setForeground(QBrush(QColor(color_hex)))
        if name == "Quote":
            fmt.setFontItalic(True)
        cursor.mergeCharFormat(fmt)
        self._refresh_outline()

    def _sync_toolbar_state(self):
        fmt = self.editor.currentCharFormat()
        self.btn_bold.setChecked(fmt.fontWeight() == QFont.Weight.Bold)
        self.btn_italic.setChecked(fmt.fontItalic())
        self.btn_underline.setChecked(fmt.fontUnderline())
        self.btn_strike.setChecked(fmt.fontStrikeOut())
        if fmt.fontPointSize() > 0:
            self.font_size_sb.blockSignals(True)
            self.font_size_sb.setValue(int(fmt.fontPointSize()))
            self.font_size_sb.blockSignals(False)

        in_table = self.editor.textCursor().currentTable() is not None
        was_visible = self.ribbon.isTabVisible(self.table_tools_idx)
        self.ribbon.setTabVisible(self.table_tools_idx, in_table)
        self.ribbon.setTabVisible(self.table_design_idx, in_table)
        if in_table and not was_visible:
            self.ribbon.setCurrentIndex(self.table_design_idx)
        elif not in_table and was_visible:
            if self.ribbon.currentIndex() in (self.table_tools_idx, self.table_design_idx):
                self.ribbon.setCurrentIndex(max(1, self._last_ribbon_idx))

    def insert_page_break(self):
        cursor = self.editor.textCursor()
        bfmt = QTextBlockFormat()
        bfmt.setPageBreakPolicy(QTextBlockFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cursor.insertBlock(bfmt)

    def insert_hr(self):
        self.editor.textCursor().insertHtml("<hr style='border: 1px solid #8A8886;'/><p></p>")

    def insert_table_dialog(self):
        dlg = TableGridDialog(self)
        if dlg.exec():
            cursor = self.editor.textCursor()
            tfmt = QTextTableFormat()
            tfmt.setBorder(1)
            tfmt.setCellPadding(6)
            tfmt.setCellSpacing(0)
            tfmt.setBorderBrush(QBrush(QColor("#8A8886")))
            tfmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
            cursor.insertTable(dlg.rows, dlg.cols, tfmt)

    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Insert Picture", "", "Images (*.png *.jpg *.jpeg *.bmp *.webp)"
        )
        if path:
            img = QImage(path)
            if not img.isNull():
                col_w = self.page_width_px // max(1, self.column_count)
                max_w = max(120, col_w - (2 * self.margin_px) - 20)
                if img.width() > max_w:
                    img = img.scaledToWidth(max_w, Qt.TransformationMode.SmoothTransformation)
                res_name = f"img_{datetime.datetime.now().strftime('%H%M%S%f')}"
                self.editor.document().addResource(QTextDocument.ResourceType.ImageResource, res_name, img)
                ifmt = QTextImageFormat()
                ifmt.setName(res_name)
                ifmt.setWidth(float(img.width()))
                ifmt.setHeight(float(img.height()))
                self.editor.textCursor().insertImage(ifmt)

    def insert_callout(self):
        self.editor.textCursor().insertHtml(
            "<table width='100%' cellpadding='10' style='background-color:#F3F9FD; border-left:4px solid #2B579A;'>"
            "<tr><td><b>Note:</b> Type your callout text here.</td></tr></table><p></p>"
        )

    def insert_link(self):
        url, ok = QInputDialog.getText(self, "Insert Hyperlink", "URL (https://...):")
        if ok and url:
            text, ok2 = QInputDialog.getText(self, "Insert Hyperlink", "Display text:", text=url)
            disp = text if (ok2 and text) else url
            self.editor.textCursor().insertHtml(f"<a href='{url}' style='color:#2B579A;'>{disp}</a> ")

    def insert_datetime(self):
        self.editor.textCursor().insertText(datetime.datetime.now().strftime("%B %d, %Y"))

    def insert_symbol(self):
        syms = ["©", "®", "™", "°", "±", "≠", "≤", "≥", "÷", "×", "∑", "π", "Ω", "→", "✓", "★"]
        choice, ok = QInputDialog.getItem(self, "Insert Symbol", "Choose symbol:", syms, 0, False)
        if ok and choice:
            self.editor.textCursor().insertText(choice)

    def insert_toc(self):
        doc = self.editor.document()
        block = doc.begin()
        entries = []
        while block.isValid():
            sz = block.charFormat().fontPointSize()
            txt = block.text().strip()
            if txt and sz >= 15:
                entries.append(f"• {txt}")
            block = block.next()
        if not entries:
            QMessageBox.information(self, "Table of Contents", "Apply Heading 1 or Heading 2 styles to paragraphs first.")
            return
        toc_html = "<h2 style='color:#2B579A;'>Table of Contents</h2>" + "<br>".join(entries) + "<hr><p></p>"
        cursor = self.editor.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        cursor.insertHtml(toc_html)

    def insert_footnote(self):
        note, ok = QInputDialog.getText(self, "Insert Footnote", "Footnote text:")
        if ok and note:
            self.editor.textCursor().insertHtml("<sup>[1]</sup>")
            end_cursor = self.editor.textCursor()
            end_cursor.movePosition(QTextCursor.MoveOperation.End)
            end_cursor.insertHtml(f"<hr><p style='font-size:9pt; color:#595959;'>[1] {note}</p>")

    def _sync_page_geometry(self):
        self.page_frame.page_width_px = self.page_width_px
        self.page_frame.page_height_px = self.page_height_px
        scale = self.zoom_percent / 100.0
        self.page_frame.setFixedWidth(int(self.page_width_px * scale))
        scaled_margin = int(round(self.margin_px * scale))
        self.page_inner.setContentsMargins(
            scaled_margin,
            scaled_margin // 2,
            scaled_margin,
            scaled_margin // 2,
        )
        self.h_ruler.sync_metrics(self.page_width_px, self.margin_px, scale)
        self._sync_vertical_ruler()
        self._on_text_changed()

    def toggle_margins(self):
        self.margin_px = 48 if self.margin_px == 96 else 96
        self._sync_page_geometry()

    def toggle_orientation(self):
        self.page_width_px, self.page_height_px = self.page_height_px, self.page_width_px
        self._sync_page_geometry()

    def toggle_paper_size(self):
        if self.page_width_px in (816, 1056):
            self.page_width_px, self.page_height_px = 794, 1123
        else:
            self.page_width_px, self.page_height_px = 816, 1056
        self._sync_page_geometry()

    def pick_page_color(self):
        col = QColorDialog.getColor(QColor("#FFFFFF"), self, "Select Page Color")
        if col.isValid():
            self.page_frame.page_bg_hex = col.name()
            self.page_frame._apply_frame_style()
            self.page_frame.update()

    def open_page_design_dialog(self):
        WatermarkAndBordersDialog(self.apply_page_design, self).exec()

    def strip_inspected_data(self, strip_hf: bool, strip_comments: bool):
        if strip_hf:
            self.header_edit.clear()
            self.footer_edit.clear()
            self.page_frame.watermark_text = ""
            self.page_frame.update()
        if strip_comments:
            position = self.editor.textCursor().position()
            clean_html = re.sub(
                r"<!--.*?-->", "", self.editor.toHtml(), flags=re.DOTALL
            )
            self.editor.setHtml(clean_html)
            cursor = self.editor.textCursor()
            cursor.setPosition(min(position, self.editor.document().characterCount() - 1))
            self.editor.setTextCursor(cursor)
            self._track_changes = False

    def apply_page_design(self, watermark: str, border_style: str, page_color: QColor):
        self.page_frame.watermark_text = "" if watermark.strip().upper() == "NONE" else watermark.strip()
        self.page_frame.border_style = border_style
        self.page_frame.border_hex = (
            "#2B579A" if border_style in ("Box (Word Blue)", "Double Border") else "#C8C6C4"
        )
        if page_color.isValid():
            self.page_frame.page_bg_hex = page_color.name()
        self.page_frame._apply_frame_style()
        self.page_frame.update()

    def toggle_dark_canvas(self):
        self.dark_page = not self.dark_page
        if self.dark_page:
            self.page_frame.page_bg_hex = "#1E1E1E"
            self.page_frame.border_hex = "#3E3E42"
            ed_style = "QTextEdit { background: transparent; border: none; color: #F3F2F1; selection-background-color: #2B579A; selection-color: #FFFFFF; }"
        else:
            self.page_frame.page_bg_hex = "#FFFFFF"
            self.page_frame.border_hex = "#C8C6C4"
            ed_style = "QTextEdit { background: transparent; border: none; color: #000000; selection-background-color: #C7E0F4; selection-color: #000000; }"
        for ed in self.column_editors:
            ed.setStyleSheet(ed_style)
            ed.viewport().setStyleSheet("background: transparent;")
        self.page_frame._apply_frame_style()
        self.page_frame.update()

    def toggle_focus_mode(self):
        self._focus_mode = not self._focus_mode
        if self._focus_mode:
            self._focus_was_maximized = self.isMaximized()
            self.showFullScreen()
            self.office_title_bar.hide()
            self.ribbon.hide()
            self.h_ruler.hide()
            self.v_ruler.hide()
            self.status_bar.hide()
        else:
            self.showMaximized() if self._focus_was_maximized else self.showNormal()
            self.office_title_bar.show()
            self.ribbon.show()
            self.h_ruler.setVisible(self.cb_ruler.isChecked())
            self.v_ruler.setVisible(self.cb_vruler.isChecked())
            self.status_bar.show()

    def toggle_split_view(self, checked: bool | None = None):
        enable = not self._split_view_enabled if checked is None else checked
        if enable == self._split_view_enabled:
            return
        if enable and self.column_count != 1:
            self.status_bar.showMessage("Split view is available with a single-column layout.", 3000)
            self.btn_split_view.setChecked(False)
            return

        self._split_view_enabled = enable
        self.btn_split_view.setChecked(enable)
        if enable:
            self._split_editor = self._make_editor_pane()
            self._split_editor.setDocument(self.editor.document())
            self._split_editor.setFont(self.editor.font())
            self.column_editors.append(self._split_editor)
            self.columns_layout.setDirection(QBoxLayout.Direction.TopToBottom)
            self.columns_layout.addWidget(self._split_editor, 1)
            self.status_bar.showMessage("Split view enabled; both panes edit the same document.", 2500)
        else:
            split_editor = self._split_editor
            if split_editor is not None:
                self.columns_layout.removeWidget(split_editor)
                self.column_editors.remove(split_editor)
                split_editor.setParent(None)
                split_editor.deleteLater()
                self._split_editor = None
            self.columns_layout.setDirection(QBoxLayout.Direction.LeftToRight)
            self.editor = self.column_editors[0]
            self.editor.setFocus()

    def _set_dirty(self, dirty: bool):
        if self._is_dirty == dirty:
            return
        self._is_dirty = dirty
        base = Path(self.current_file).name if self.current_file else "Document1"
        suffix = "*" if dirty else ""
        self.doc_title_label.setText(f"{base}{suffix} - Word")
        self.setWindowTitle(f"{base}{suffix} - Word")

    def _confirm_discard_unsaved(self) -> bool:
        if not self._is_dirty or not self.editor.toPlainText().strip():
            return True
        res = QMessageBox.question(
            self,
            "Microsoft Word",
            "Do you want to save changes to your document?",
            QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Save
        )
        if res == QMessageBox.StandardButton.Save:
            self.save_file()
            return not self._is_dirty
        return res == QMessageBox.StandardButton.Discard

    def set_zoom(self, val: int):
        delta_steps = (val - self._last_zoom_applied) // 10
        if delta_steps != 0:
            for ed in self.column_editors:
                if delta_steps > 0:
                    ed.zoomIn(delta_steps)
                else:
                    ed.zoomOut(abs(delta_steps))
            self._last_zoom_applied += delta_steps * 10
        self.zoom_percent = val
        self.zoom_factor = val / 100.0
        self.zoom_lbl.setText(f"{val}%")
        self._sync_page_geometry()

    def open_zoom_dialog(self):
        value, accepted = QInputDialog.getInt(
            self, "Zoom", "Zoom percentage:", self.zoom_percent, 50, 200, 5
        )
        if accepted:
            self.zoom_slider.setValue(value)

    def transform_case(self, mode: str):
        cursor = self.editor.textCursor()
        if cursor.hasSelection():
            txt = cursor.selectedText()
            cursor.insertText(txt.upper() if mode == "upper" else txt.lower())

    def open_find_replace(self):
        AdvancedFindReplaceDialog(self.editor, self).exec()

    def _legacy_open_find_replace(self):
        dlg = FindReplaceDialog(self.editor, self)
        dlg.show()

    def _nav_find(self):
        q = self.nav_search.text()
        if not q:
            self.nav_results_list.clear()
            return
        self.nav_results_list.clear()
        text = self.editor.toPlainText()
        for match in re.finditer(re.escape(q), text, re.IGNORECASE):
            position = match.start()
            line = text.count("\n", 0, position) + 1
            item = QListWidgetItem(f"Line {line}: {match.group(0)}")
            item.setData(Qt.ItemDataRole.UserRole, position)
            item.setData(Qt.ItemDataRole.UserRole + 1, match.end())
            self.nav_results_list.addItem(item)
        self.nav_tabs.setCurrentWidget(self.nav_results_list)
        if not self.editor.find(q):
            c = self.editor.textCursor()
            c.movePosition(QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(c)
            self.editor.find(q)

    def _jump_to_search_result(self, item: QListWidgetItem):
        cursor = self.editor.textCursor()
        position = int(item.data(Qt.ItemDataRole.UserRole))
        cursor.setPosition(position)
        cursor.setPosition(
            int(item.data(Qt.ItemDataRole.UserRole + 1)),
            QTextCursor.MoveMode.KeepAnchor,
        )
        self.editor.setTextCursor(cursor)
        self.editor.setFocus()

    def _jump_to_page_item(self, item: QListWidgetItem):
        page = int(item.data(Qt.ItemDataRole.UserRole))
        self.scroll_area.verticalScrollBar().setValue(
            int((page - 1) * self.page_height_px * self.zoom_factor)
        )

    def show_navigation_pane(self):
        self.cb_nav.setChecked(True)
        self.nav_pane.show()
        self.nav_search.setFocus()

    def _refresh_outline(self):
        self.outline_list.clear()
        block = self.editor.document().begin()
        while block.isValid():
            if block.charFormat().fontPointSize() >= 15 and block.text().strip():
                item = QListWidgetItem(block.text().strip())
                item.setData(Qt.ItemDataRole.UserRole, block.position())
                self.outline_list.addItem(item)
            block = block.next()

    def _jump_to_heading(self, item: QListWidgetItem):
        pos = item.data(Qt.ItemDataRole.UserRole)
        cursor = self.editor.textCursor()
        cursor.setPosition(pos)
        self.editor.setTextCursor(cursor)
        self.editor.setFocus()

    def _execute_tell_me(self):
        cmd = self.search_box.text().strip().lower()
        self.search_box.clear()
        if "pdf" in cmd:
            self.export_pdf()
        elif "table" in cmd:
            self.insert_table_dialog()
        elif "print" in cmd:
            self.print_document()
        elif "find" in cmd or "replace" in cmd:
            self.open_find_replace()
        elif "save" in cmd:
            self.save_file()
        elif "image" in cmd or "picture" in cmd:
            self.insert_image()
        elif "dark" in cmd:
            self.toggle_dark_canvas()
        elif "count" in cmd:
            self.show_word_count_dialog()
        elif "header" in cmd:
            self.focus_header()
        elif "footer" in cmd:
            self.focus_footer()
        elif "column" in cmd:
            self.cycle_columns()
        elif "recover" in cmd or "draft" in cmd:
            self.recover_autosave_draft(manual=True)
        elif "sample" in cmd:
            self.load_sample_document()
        elif "file" in cmd or "backstage" in cmd or "info" in cmd:
            self.open_backstage(3 if "info" in cmd else 0)

    def new_file(self):
        if not self._confirm_discard_unsaved():
            return
        self.editor.clear()
        self.apply_document_theme(self._document_style)
        for ed in self.column_editors[1:]:
            ed.clear()
        self.header_edit.clear()
        self.footer_edit.clear()
        self.current_file = None
        self._is_dirty = False
        self.doc_title_label.setText("Document1 - Word")
        self.setWindowTitle("Document1 - Word")
        self._clear_autosave_draft()

    def open_file(self) -> bool:
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Document", "",
            "Word & Text Files (*.docx *.html *.htm *.txt *.md);;All Files (*)"
        )
        if not path:
            return False
        self.open_path(path)
        return True

    def open_path(self, path: str):
        ext = Path(path).suffix.lower()
        if ext == ".docx" and HAS_DOCX:
            self._load_docx(path)
        elif ext in (".html", ".htm"):
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                raw_html = f.read()
            for line in raw_html.splitlines()[:4]:
                if line.startswith("<!-- WINWORD_HEADER:") and line.endswith(" -->"):
                    self.header_edit.setText(line[20:-4])
                elif line.startswith("<!-- WINWORD_FOOTER:") and line.endswith(" -->"):
                    self.footer_edit.setText(line[20:-4])
            self.editor.setHtml(raw_html)
        else:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                self.editor.setPlainText(f.read())

        self.current_file = path
        self.add_recent_file(path)
        name = Path(path).name
        self._is_dirty = False
        self.doc_title_label.setText(f"{name} - Word")
        self.setWindowTitle(f"{name} - Word")
        self._refresh_outline()

    def _load_docx(self, path: str):
        doc = docx.Document(path)
        self.editor.clear()
        cursor = self.editor.textCursor()
        from docx.oxml.text.paragraph import CT_P
        from docx.oxml.table import CT_Tbl
        from docx.text.paragraph import Paragraph
        from docx.table import Table

        first_block = True
        for child in doc.element.body.iterchildren():
            if isinstance(child, CT_Tbl):
                tbl = Table(child, doc)
                rows_n = len(tbl.rows)
                cols_n = len(tbl.columns)
                if rows_n > 0 and cols_n > 0:
                    if not first_block:
                        cursor.insertBlock()
                    first_block = False
                    tfmt = QTextTableFormat()
                    tfmt.setBorder(1)
                    tfmt.setCellPadding(5)
                    tfmt.setBorderBrush(QBrush(QColor("#8A8886")))
                    tfmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
                    qtbl = cursor.insertTable(rows_n, cols_n, tfmt)
                    for r_i, row in enumerate(tbl.rows):
                        for c_i, cell in enumerate(row.cells):
                            cell_cur = qtbl.cellAt(r_i, c_i).firstCursorPosition()
                            cell_cur.insertText(cell.text.strip())
                    cursor.movePosition(QTextCursor.MoveOperation.End)
                continue
            if not isinstance(child, CT_P):
                continue
            para = Paragraph(child, doc)
            if not first_block:
                cursor.insertBlock()
            first_block = False
            bfmt = QTextBlockFormat()
            if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                bfmt.setAlignment(Qt.AlignmentFlag.AlignCenter)
            elif para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                bfmt.setAlignment(Qt.AlignmentFlag.AlignRight)
            elif para.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                bfmt.setAlignment(Qt.AlignmentFlag.AlignJustify)
            cursor.setBlockFormat(bfmt)

            is_h1 = para.style.name.startswith("Heading 1")
            is_h2 = para.style.name.startswith("Heading 2")

            for run in para.runs:
                cfmt = QTextCharFormat()
                cfmt.setFontFamily(run.font.name or "Calibri")
                if is_h1:
                    cfmt.setFontPointSize(20)
                    cfmt.setFontWeight(QFont.Weight.Bold)
                    cfmt.setForeground(QBrush(QColor("#2B579A")))
                elif is_h2:
                    cfmt.setFontPointSize(15)
                    cfmt.setFontWeight(QFont.Weight.Bold)
                    cfmt.setForeground(QBrush(QColor("#2B579A")))
                else:
                    pt = run.font.size.pt if run.font.size else 11
                    cfmt.setFontPointSize(pt)
                    cfmt.setFontWeight(QFont.Weight.Bold if run.bold else QFont.Weight.Normal)
                cfmt.setFontItalic(bool(run.italic))
                cfmt.setFontUnderline(bool(run.underline))
                cursor.insertText(run.text, cfmt)

        if doc.sections:
            self.header_edit.setText(" ".join(p.text for p in doc.sections[0].header.paragraphs if p.text.strip()))
            self.footer_edit.setText(" ".join(p.text for p in doc.sections[0].footer.paragraphs if p.text.strip()))

    def save_file(self):
        if not self.current_file:
            return self.save_file_as()
        self._write_to_path(self.current_file)

    def save_file_as(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Document As", "Document1.docx",
            "Word Document (*.docx);;HTML Document (*.html);;Plain Text (*.txt)"
        )
        if not path:
            return
        self.current_file = path
        self._write_to_path(path)
        name = Path(path).name
        self.doc_title_label.setText(f"{name} - Word")
        self.setWindowTitle(f"{name} - Word")

    def _write_to_path(self, path: str):
        ext = Path(path).suffix.lower()
        if ext == ".docx" and HAS_DOCX:
            doc = docx.Document()
            if self.header_edit.text().strip() and doc.sections:
                doc.sections[0].header.paragraphs[0].text = self.header_edit.text().strip()
            if self.footer_edit.text().strip() and doc.sections:
                doc.sections[0].footer.paragraphs[0].text = self.footer_edit.text().strip()

            from PyQt6.QtGui import QTextTable
            visited_tables = set()
            block = self.editor.document().begin()
            first = True
            while block.isValid():
                cur_tmp = QTextCursor(block)
                qtbl = cur_tmp.currentTable()
                if qtbl is not None:
                    if id(qtbl) not in visited_tables:
                        visited_tables.add(id(qtbl))
                        dtbl = doc.add_table(rows=qtbl.rows(), cols=qtbl.columns())
                        dtbl.style = "Table Grid"
                        for r_i in range(qtbl.rows()):
                            for c_i in range(qtbl.columns()):
                                dtbl.cell(r_i, c_i).text = qtbl.cellAt(r_i, c_i).firstCursorPosition().block().text()
                        first = False
                    block = block.next()
                    continue
                p = doc.paragraphs[0] if first else doc.add_paragraph()
                first = False
                align = block.blockFormat().alignment()
                if align == Qt.AlignmentFlag.AlignCenter:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif align == Qt.AlignmentFlag.AlignRight:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                elif align == Qt.AlignmentFlag.AlignJustify:
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

                import io
                from docx.shared import Inches
                it = block.begin()
                while not it.atEnd():
                    frag = it.fragment()
                    if frag.isValid():
                        cf = frag.charFormat()
                        if cf.isImageFormat():
                            ifmt = cf.toImageFormat()
                            res = self.editor.document().resource(QTextDocument.ResourceType.ImageResource, ifmt.name())
                            if isinstance(res, QImage) and not res.isNull():
                                from PyQt6.QtCore import QBuffer, QIODevice
                                buf = QBuffer()
                                buf.open(QIODevice.OpenModeFlag.WriteOnly)
                                res.save(buf, "PNG")
                                img_stream = io.BytesIO(bytes(buf.data()))
                                r = p.add_run()
                                w_in = (ifmt.width() or res.width()) / 96.0
                                r.add_picture(img_stream, width=Inches(max(0.25, min(6.5, w_in))))
                            it += 1
                            continue
                        r = p.add_run(frag.text())
                        cf = frag.charFormat()
                        r.bold = cf.fontWeight() == QFont.Weight.Bold
                        r.italic = cf.fontItalic()
                        r.underline = cf.fontUnderline()
                        if cf.fontPointSize() > 0:
                            r.font.size = Pt(cf.fontPointSize())
                        if cf.fontFamily():
                            r.font.name = cf.fontFamily()
                    it += 1
                block = block.next()
            doc.save(path)
        elif ext in (".html", ".htm"):
            meta = f"<!-- WINWORD_HEADER:{self.header_edit.text()} -->\n<!-- WINWORD_FOOTER:{self.footer_edit.text()} -->\n"
            with open(path, "w", encoding="utf-8") as f:
                f.write(meta + self.editor.toHtml())
        else:
            with open(path, "w", encoding="utf-8") as f:
                f.write(self.editor.toPlainText())

        self.add_recent_file(path)
        self._is_dirty = False
        name = Path(path).name
        self.doc_title_label.setText(f"{name} - Word")
        self.setWindowTitle(f"{name} - Word")
        self._clear_autosave_draft()
        self.status_bar.showMessage(f"Saved: {path}", 3000)

    def _printable_document(self) -> QTextDocument:
        clone = QTextDocument()
        hdr = self.header_edit.text().strip()
        ftr = self.footer_edit.text().strip()
        prefix = f"<p style='color:#595959; font-size:9pt; border-bottom:1px solid #C8C6C4;'>{hdr}</p>" if hdr else ""
        suffix = f"<hr><p style='color:#595959; font-size:9pt;'>{ftr}</p>" if ftr else ""
        clone.setHtml(prefix + self.editor.toHtml() + suffix)
        return clone

    def export_pdf(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export PDF", "Document1.pdf", "PDF Files (*.pdf)")
        if not path:
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._configure_printer(printer)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(path)
        self._printable_document().print(printer)
        self.status_bar.showMessage(f"Exported PDF: {path}", 4000)

    def print_document(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._configure_printer(printer)
        dlg = QPrintDialog(printer, self)
        if dlg.exec():
            self._printable_document().print(printer)

    def _configure_printer(self, printer: QPrinter):
        state = self.page_setup_state
        printer.setPageOrientation(
            QPageLayout.Orientation.Landscape
            if state.get("orientation") == "Landscape"
            else QPageLayout.Orientation.Portrait
        )
        paper_id = {
            "Letter": QPageSize.PageSizeId.Letter,
            "A4": QPageSize.PageSizeId.A4,
            "Legal": QPageSize.PageSizeId.Legal,
        }.get(state.get("paper_label", "Letter"), QPageSize.PageSizeId.Letter)
        printer.setPageSize(QPageSize(paper_id))
        printer.setCopyCount(self.backstage.print_copies_sb.value())

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        preview = QPrintPreviewDialog(printer, self)
        doc = self._printable_document()
        preview.paintRequested.connect(doc.print)
        preview.exec()

    def load_sample_document(self):
        self.current_file = None
        self.doc_title_label.setText("Sample_Architecture_Spec.docx - Word")
        self.setWindowTitle("Sample_Architecture_Spec.docx - Word")
        self.header_edit.setText("SYSTEMS ARCHITECTURE SPECIFICATION — REV 2.4")
        self.footer_edit.setText("Page 1 of 1  |  WinWord Desktop for Arch Linux")
        self.editor.setHtml("""
            <h1 style='color:#2B579A; font-size:24pt; margin-bottom:4px;'>Arch Linux Desktop Subsystem Design</h1>
            <p style='color:#595959; font-size:11pt;'><b>Author:</b> Bravin Evans Kiplagat &nbsp;|&nbsp; <b>Date:</b> December 3, 2026</p>
            <hr>
            <h2 style='color:#2B579A; font-size:15pt;'>1. Overview</h2>
            <p>This sample document verifies page margins, transparent canvas rendering, multi-column switching (<b>Ctrl+Shift+M</b>), and automatic draft recovery (<b>Ctrl+Shift+R</b>).</p>
            <table width='100%' cellpadding='10' style='background-color:#F3F9FD; border-left:4px solid #2B579A;'>
              <tr><td><b>Key Shortcut Reference:</b> Press <b>Ctrl+Shift+M</b> to cycle 1, 2, or 3 columns, and <b>Ctrl+Shift+R</b> to recover any autosaved draft snapshot.</td></tr>
            </table>
            <h2 style='color:#2B579A; font-size:15pt;'>2. Verification Checklist</h2>
            <ul>
              <li>Ribbon groups align cleanly without clipped button text.</li>
              <li>Document text sits directly on the white page sheet without inner gray borders.</li>
              <li>Headers, footers, and live word/page counters update dynamically.</li>
            </ul>
            <h2 style='color:#2B579A; font-size:15pt;'>3. Release Packaging</h2>
            <ol>
              <li>Update <code>winword.py</code> in <code>~/winword-arch</code>.</li>
              <li>Build and install locally with <code>makepkg -sfi</code>.</li>
            </ol>
        """)
        self._refresh_outline()
        self.status_bar.showMessage("Loaded sample document", 3000)

    def load_template(self, kind: str):
        if kind == "single":
            self.header_edit.clear()
            self.footer_edit.clear()
            self.editor.setHtml("<p style='margin:0;'>Start typing here.</p>")
        elif kind == "apa":
            self.header_edit.setText("RESEARCH PAPER")
            self.footer_edit.setText("Page 1")
            self.editor.setHtml("""
                <h1 style='text-align:center; font-size:16pt;'>Research Paper Title</h1>
                <p style='text-align:center;'>Author Name<br>Institutional Affiliation</p>
                <h2>Abstract</h2><p>Write a concise abstract describing the research question, method, and findings.</p>
                <h2>Introduction</h2><p>Introduce the topic and state the purpose of this paper.</p>
                <h2>References</h2><p>Author, A. A. (Year). Title of work. Publisher.</p>
            """)
        elif kind == "cover_letter":
            self.header_edit.setText("BUSINESS COVER LETTER")
            self.footer_edit.clear()
            self.editor.setHtml("""
                <p>Your Name<br>Street Address<br>City, State ZIP<br>Email | Phone</p>
                <p>Date</p><p>Hiring Manager<br>Company Name<br>Company Address</p>
                <p>Dear Hiring Manager:</p>
                <p>Introduce yourself and explain why you are writing.</p>
                <p>Describe relevant experience and how it can benefit the organization.</p>
                <p>Sincerely,<br>Your Name</p>
            """)
        elif kind == "report":
            self.header_edit.setText("QUARTERLY TECHNICAL REPORT")
            self.footer_edit.setText("Confidential — Internal Systems Engineering")
            self.editor.setHtml("""
                <h1 style='color:#2B579A; font-size:24pt;'>QUARTERLY TECHNICAL REPORT</h1>
                <p style='color:#595959; font-size:12pt;'>Prepared by Systems Engineering | December 2026</p>
                <hr>
                <h2 style='color:#2B579A; font-size:15pt;'>1. Executive Summary</h2>
                <p>Enter your high-level project overview and primary objectives here.</p>
                <h2 style='color:#2B579A; font-size:15pt;'>2. Key Findings</h2>
                <ul><li>Performance metrics exceeded baseline targets.</li><li>System latency remained under 15ms.</li></ul>
            """)
        elif kind == "resume":
            self.header_edit.setText("BRAVIN EVANS KIPLAGAT — CURRICULUM VITAE")
            self.footer_edit.setText("Nairobi, Kenya • bravinevans1@gmail.com")
            self.editor.setHtml("""
                <h1 style='color:#2B579A; font-size:22pt; margin-bottom:2px;'>BRAVIN EVANS KIPLAGAT</h1>
                <p style='color:#595959;'>Nairobi, Kenya • bravinevans1@gmail.com • github.com/bravinevans</p>
                <hr>
                <h2 style='color:#2B579A; font-size:14pt;'>TECHNICAL SKILLS</h2>
                <p><b>Languages:</b> C, x86_64 Assembly, Rust, Python, Dart/Flutter, TypeScript</p>
                <p><b>Systems:</b> Linux Kernel Internals, Arch Linux Packaging, PyQt6, GTK4</p>
                <h2 style='color:#2B579A; font-size:14pt;'>PROJECTS</h2>
                <p><b>Kernec OS Kernel</b> — Higher-half x86_64 kernel built from scratch in C and Assembly.</p>
            """)
        elif kind == "notes":
            self.header_edit.setText("MEETING NOTES")
            self.footer_edit.setText("December 3, 2026")
            self.editor.setHtml("""
                <h1 style='color:#2B579A; font-size:20pt;'>MEETING NOTES</h1>
                <p><b>Date:</b> December 3, 2026 &nbsp;&nbsp; <b>Location:</b> Main Campus</p>
                <hr>
                <h2 style='color:#2B579A; font-size:14pt;'>Agenda</h2>
                <ol><li>Review sprint deliverables</li><li>Architecture sign-off</li></ol>
                <h2 style='color:#2B579A; font-size:14pt;'>Action Items</h2>
                <ul><li>Finalize PKGBUILD and push release tag.</li></ul>
            """)
        self._refresh_outline()

    def _on_text_changed(self):
        pages = self._total_pages()
        target_h = max(self.page_height_px, pages * self.page_height_px)
        scale = self.zoom_percent / 100.0
        self.page_frame.setMinimumHeight(int(target_h * scale))
        self.v_ruler.setFixedHeight(int(target_h * scale))
        self.page_frame.update()
        self.v_ruler.update()
        self._refresh_footer_tokens()
        self._set_dirty(True)
        self._update_stats()

    def _all_plain_text(self) -> str:
        seen_documents = set()
        texts = []
        for editor in self.column_editors:
            doc_id = id(editor.document())
            if doc_id not in seen_documents:
                seen_documents.add(doc_id)
                text = editor.toPlainText().strip()
                if text:
                    texts.append(text)
        return "\n".join(texts)

    def _update_stats(self):
        txt = self._all_plain_text()
        words = len(txt.split())
        chars = len(txt)
        total_pages = self._total_pages()
        self.page_lbl.setText(f"Page {self._current_page()} of {total_pages}")
        self.words_lbl.setText(f"{words} words")
        self.chars_lbl.setText(f"{chars} characters")
        if self.nav_pages_list.count() != total_pages:
            self.nav_pages_list.clear()
            for page in range(1, total_pages + 1):
                item = QListWidgetItem(f"Page {page}")
                item.setData(Qt.ItemDataRole.UserRole, page)
                self.nav_pages_list.addItem(item)

    def show_word_count_dialog(self):
        txt = self.editor.toPlainText()
        words = len(txt.split())
        chars_with = len(txt)
        chars_no = len(txt.replace(" ", "").replace("\n", ""))
        paras = self.editor.document().blockCount()
        QMessageBox.information(
            self, "Word Count",
            f"Paragraphs: {paras}\nWords: {words}\nCharacters (no spaces): {chars_no}\nCharacters (with spaces): {chars_with}"
        )

    def open_go_to_page_dialog(self):
        page, accepted = QInputDialog.getInt(
            self, "Go To Page", "Page number:", self._current_page(), 1, self._total_pages()
        )
        if accepted:
            target_y = int((page - 1) * self.page_height_px * self.zoom_factor)
            self.scroll_area.verticalScrollBar().setValue(target_y)

    def _connect_shortcuts(self):
        QAction("New", self, shortcut=QKeySequence.StandardKey.New, triggered=self.new_file)
        QAction("Open", self, shortcut=QKeySequence.StandardKey.Open, triggered=self.open_file)
        QAction("Save", self, shortcut=QKeySequence.StandardKey.Save, triggered=self.save_file)
        QAction("Print", self, shortcut=QKeySequence.StandardKey.Print, triggered=self.print_document)
        QAction("Find", self, shortcut=QKeySequence.StandardKey.Find, triggered=self.show_navigation_pane)
        QAction("Cycle Columns", self, shortcut=QKeySequence("Ctrl+Shift+M"), triggered=self.cycle_columns)
        QAction("Recover Draft", self, shortcut=QKeySequence("Ctrl+Shift+R"), triggered=lambda: self.recover_autosave_draft(manual=True))

    def closeEvent(self, event):
        self.write_autosave_draft()
        super().closeEvent(event)


    def _sync_vertical_ruler(self):
        self.v_ruler.sync_metrics(
            page_height_px=self.page_frame.page_height_px,
            margin_y_px=self.margin_px // 2,
            scroll_y=self.scroll_area.verticalScrollBar().value(),
            zoom=self.zoom_factor,
        )

    def open_font_dialog(self):
        FontSettingsDialog(self.editor.currentCharFormat(), self.editor.mergeCurrentCharFormat, self).exec()

    def open_paragraph_dialog(self):
        ParagraphSettingsDialog(self.editor.textCursor().blockFormat(), self.editor.textCursor().mergeBlockFormat, self).exec()

    def open_page_setup_dialog(self):
        def _apply(st):
            self.page_setup_state.update(st)
            self._sync_vertical_ruler()
        PageSetupDialog(self.page_setup_state, _apply, self).exec()

    def open_equation_dialog(self):
        EquationEditorDialog(lambda eq: self.editor.textCursor().insertText(f"\n{eq}\n"), self).exec()

    def open_chart_dialog(self):
        ChartBuilderDialog(lambda img: self.editor.textCursor().insertImage(img), self).exec()

    def open_citations_dialog(self):
        CitationManagerDialog(
            self.citation_sources,
            lambda c: self.editor.textCursor().insertText(c),
            lambda b: self.editor.textCursor().insertText(f"\n{b}\n"),
            self,
        ).exec()

    def toggle_clipboard_dock(self):
        if self.clip_dock is None:
            self.clip_dock = ClipboardHistoryDock(lambda t: self.editor.textCursor().insertText(t), self)
            self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, self.clip_dock)
        self.clip_dock.setVisible(not self.clip_dock.isVisible())

    def toggle_nav_dock(self):
        if self.nav_dock is None:
            self.nav_dock = NavigationPaneDock(self.editor, self)
            self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, self.nav_dock)
        self.nav_dock.refresh_headings()
        self.nav_dock.setVisible(not self.nav_dock.isVisible())

    def toggle_comments_dock(self):
        if self.comments_dock is None:
            self.comments_dock = CommentsAndReviewDock(self.editor, self)
            self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.comments_dock)
        self.comments_dock.setVisible(not self.comments_dock.isVisible())

    def _build_mailings_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_cr = RibbonGroup("Create")
        g_cr.add_widget(ribbon_btn("Envelopes", "envelope", "Create Envelope Layout", large=True, slot=lambda: self.editor.textCursor().insertText("«FirstName» «LastName»\n«Company»\n«City»\n")))
        g_cr.add_widget(ribbon_btn("Labels", "table", "Create Mailing Labels", large=True, slot=self.insert_table_dialog))
        layout.addWidget(g_cr)
        layout.addWidget(v_sep())

        g_start = RibbonGroup("Start Mail Merge")
        g_start.add_widget(ribbon_btn("Select\nRecipients", "folder", "Import CSV, JSON, or SQLite Recipients", large=True, slot=lambda: RecipientListDialog(self.mail_merge, self).exec()))
        layout.addWidget(g_start)
        layout.addWidget(v_sep())

        g_fields = RibbonGroup("Write & Insert Fields")
        g_fields.add_widget(ribbon_btn("Address\nBlock", "callout", "Insert Address Block", large=True, slot=lambda: self.editor.textCursor().insertText("«FirstName» «LastName»\n«Company»\n«City»")))
        g_fields.add_widget(ribbon_btn("Greeting\nLine", "link", "Insert Greeting Line", large=True, slot=lambda: self.editor.textCursor().insertText("Dear «FirstName» «LastName»,\n")))
        g_fields.add_widget(ribbon_btn("Insert\nMerge Field", "symbol", "Insert Next Merge Field Token", large=True, slot=lambda: self.editor.textCursor().insertText("«Field»")))
        layout.addWidget(g_fields)
        layout.addWidget(v_sep())

        g_prev = RibbonGroup("Preview Results")
        g_prev.add_widget(ribbon_btn("Preview\nResults", "find", "Render Active Recipient Values", large=True, slot=lambda: RecipientListDialog(self.mail_merge, self).exec()))
        g_prev.add_widget(ribbon_btn("Next\nRecord", "redo", "Advance to Next Recipient Record", large=True, slot=lambda: RecipientListDialog(self.mail_merge, self).exec()))
        layout.addWidget(g_prev)
        layout.addStretch()
        return tab

    def _insert_next_merge_field(self):
        flds = self.mail_merge.fields()
        if flds:
            idx = self._mf_cycle % len(flds)
            self._mf_cycle = idx + 1
            self.editor.textCursor().insertText(f"«{flds[idx]}»")

    def _next_merge_record(self):
        if self.mail_merge.records:
            self.mail_merge.current_idx = (self.mail_merge.current_idx + 1) % len(self.mail_merge.records)
            self._preview_mail_merge()

    def _preview_mail_merge(self):
        rendered = self.mail_merge.render_text(self.editor.toPlainText())
        self.editor.setPlainText(rendered)

    def _build_developer_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(8, 2, 8, 2)
        layout.setSpacing(4)

        g_code = RibbonGroup("Code & Automation")
        g_code.add_widget(ribbon_btn("Macro\nIDE", "inspect", "Open Python DOM Scripting IDE", large=True, slot=lambda: MacroScriptIDEDialog(self, self).exec()))
        g_code.add_widget(ribbon_btn("Insert\nEquation", "equation", "Open Native Equation Editor", large=True, slot=self.open_equation_dialog))
        g_code.add_widget(ribbon_btn("Insert\nChart", "chart", "Insert Data Chart", large=True, slot=self.open_chart_dialog))
        layout.addWidget(g_code)
        layout.addWidget(v_sep())

        g_rev = RibbonGroup("Panes & Security")
        g_rev.add_widget(ribbon_btn("Navigation\nPane", "find", "Toggle Navigation Pane", large=True, slot=self.toggle_nav_dock))
        g_rev.add_widget(ribbon_btn("Comments\nPane", "comment", "Toggle Comments Pane", large=True, slot=self.toggle_comments_dock))
        g_rev.add_widget(ribbon_btn("Manage\nSources", "citation", "Citation & Bibliography Manager", large=True, slot=self.open_citations_dialog))
        g_rev.add_widget(ribbon_btn("Doc\nInspector", "lock", "Document Properties & Metadata Inspector", large=True, slot=lambda: DocumentPropertiesDialog(self.sec_meta, self).exec()))
        layout.addWidget(g_rev)
        layout.addStretch()
        return tab

    def _apply_ruler_indents(self, first_line_pt: float, left_pt: float, right_pt: float):
        cur = self.editor.textCursor()
        bfmt = QTextBlockFormat()
        bfmt.setTextIndent(first_line_pt)
        bfmt.setLeftMargin(left_pt)
        bfmt.setRightMargin(right_pt)
        cur.mergeBlockFormat(bfmt)

    def _sync_ruler_from_cursor(self):
        bfmt = self.editor.textCursor().blockFormat()
        self.h_ruler.set_indents_pt(bfmt.textIndent(), bfmt.leftMargin(), bfmt.rightMargin())

    def _handle_titlebar_command(self, cmd: str):
        if cmd.startswith("find_text:"):
            q = cmd.split(":", 1)[1]
            self.editor.find(q)
            return
        mapping = {
            "font_dialog": self.open_font_dialog,
            "para_dialog": self.open_paragraph_dialog,
            "page_setup": self.open_page_setup_dialog,
            "insert_table": self.insert_table_dialog,
            "insert_image": self.insert_image,
            "insert_equation": self.open_equation_dialog,
            "insert_chart": self.open_chart_dialog,
            "find_replace": self.open_find_replace,
            "word_count": self.show_word_count_dialog,
            "focus_mode": self.toggle_focus_mode,
            "dark_canvas": self.toggle_dark_canvas,
            "macro_ide": lambda: MacroScriptIDEDialog(self, self).exec(),
            "mail_merge": lambda: RecipientListDialog(self.mail_merge, self).exec(),
        }
        fn = mapping.get(cmd)
        if fn:
            fn()


    def _enter_header_footer_mode(self):
        self.hf_banner.show()
        self.ribbon.setTabVisible(self.header_footer_idx, True)
        self.ribbon.setCurrentIndex(self.header_footer_idx)
        self.editor.setStyleSheet(self.editor.styleSheet() + " QTextEdit { color: #8A8886; }")

    def _exit_header_footer_mode(self):
        self.hf_banner.hide()
        self.ribbon.setTabVisible(self.header_footer_idx, False)
        if self.ribbon.currentIndex() == self.header_footer_idx:
            self.ribbon.setCurrentIndex(max(1, self._last_ribbon_idx))
        self.editor.setStyleSheet(self.editor.styleSheet().replace(" QTextEdit { color: #8A8886; }", ""))
        self.editor.setFocus()

    def toggle_gridlines_overlay(self):
        self.grid_overlay.setGeometry(self.page_frame.rect())
        self.grid_overlay.setVisible(not self.grid_overlay.isVisible())

    def toggle_track_changes(self):
        self._track_changes = not self._track_changes
        self.status_bar.showMessage(
            "Track Changes is on" if self._track_changes else "Track Changes is off",
            2500,
        )

    def accept_tracked_change(self):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            self.status_bar.showMessage("Select a tracked change to accept.", 2500)
            return
        is_deletion = cursor.charFormat().fontStrikeOut()
        if is_deletion:
            cursor.removeSelectedText()
        else:
            fmt = QTextCharFormat()
            fmt.setForeground(QBrush(QColor("#252423")))
            fmt.setFontUnderline(False)
            cursor.mergeCharFormat(fmt)
        self.status_bar.showMessage("Accepted selected change", 2500)

    def reject_tracked_change(self):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            self.status_bar.showMessage("Select a tracked change to reject.", 2500)
            return
        if cursor.charFormat().fontStrikeOut():
            fmt = QTextCharFormat()
            fmt.setForeground(QBrush(QColor("#252423")))
            fmt.setFontStrikeOut(False)
            cursor.mergeCharFormat(fmt)
        else:
            cursor.removeSelectedText()
        self.status_bar.showMessage("Rejected selected change", 2500)


    def _clear_all_formatting(self):
        cur = self.editor.textCursor()
        cur.setCharFormat(QTextCharFormat())
        self.editor.setCurrentCharFormat(QTextCharFormat())

    def _toggle_strike(self):
        fmt = QTextCharFormat()
        fmt.setFontStrikeOut(not self.editor.currentCharFormat().fontStrikeOut())
        self.editor.mergeCurrentCharFormat(fmt)

    def _toggle_sub(self):
        fmt = QTextCharFormat()
        is_sub = self.editor.currentCharFormat().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSubScript
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignNormal if is_sub else QTextCharFormat.VerticalAlignment.AlignSubScript)
        self.editor.mergeCurrentCharFormat(fmt)

    def _toggle_sup(self):
        fmt = QTextCharFormat()
        is_sup = self.editor.currentCharFormat().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSuperScript
        fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignNormal if is_sup else QTextCharFormat.VerticalAlignment.AlignSuperScript)
        self.editor.mergeCurrentCharFormat(fmt)

    def _nudge_indent(self, delta_pt: float):
        cur = self.editor.textCursor()
        bf = cur.blockFormat()
        bf.setLeftMargin(max(0.0, bf.leftMargin() + delta_pt))
        cur.setBlockFormat(bf)

    def _toggle_pilcrow(self, on: bool):
        opt = self.editor.document().defaultTextOption()
        flags = opt.flags()
        if on:
            flags |= QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators
        else:
            flags &= ~(QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators)
        opt.setFlags(flags)
        self.editor.document().setDefaultTextOption(opt)

    def _insert_cover_page(self):
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.Start)
        cur.insertText("DOCUMENT TITLE\nSubtitle & Executive Summary\n\nAuthor: Bravin Evans Kiplagat\n\n")

    def _set_para_indent_in(self, left_in=None, right_in=None):
        cur = self.editor.textCursor()
        bf = QTextBlockFormat()
        if left_in is not None:
            bf.setLeftMargin(left_in * 72.0)
        if right_in is not None:
            bf.setRightMargin(right_in * 72.0)
        cur.mergeBlockFormat(bf)

    def _set_para_spacing_pt(self, before_pt=None, after_pt=None):
        cur = self.editor.textCursor()
        bf = QTextBlockFormat()
        if before_pt is not None:
            bf.setTopMargin(float(before_pt))
        if after_pt is not None:
            bf.setBottomMargin(float(after_pt))
        cur.mergeBlockFormat(bf)


    def apply_document_theme(self, *args, **kwargs):
        name = str(args[0] if args else kwargs.get("name", "Office"))
        palettes = {
            "Office": ("#2B579A", "Calibri", "Georgia"),
            "Facet": ("#217346", "Aptos", "Aptos Display"),
            "Integral": ("#1F4E79", "Arial", "Cambria"),
            "Ion": ("#80397B", "Candara", "Georgia"),
            "Slice": ("#D24726", "Segoe UI", "Segoe UI"),
            "Minimalist": ("#323130", "Carlito", "Carlito"),
        }
        if name not in palettes:
            name = "Office"
        accent, body_font, heading_font = palettes[name]
        self._document_style = name

        cursor = self.editor.textCursor()
        block = self.editor.document().begin()
        heading_index = 0
        while block.isValid():
            text = block.text().strip()
            if text:
                cf = block.charFormat()
                size = cf.fontPointSize()
                weight = cf.fontWeight()
                is_heading = heading_index == 0 or size >= 15 or weight >= QFont.Weight.Bold
                fmt = QTextCharFormat()
                fmt.setForeground(QBrush(QColor(accent if is_heading else "#252423")))
                fmt.setFontFamily(heading_font if is_heading else body_font)
                fmt.setFontPointSize(float(16 if is_heading else (11 if size <= 0 else size)))
                fmt.setFontWeight(QFont.Weight.Bold if is_heading else QFont.Weight.Normal)
                block_cursor = QTextCursor(block)
                block_cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
                block_cursor.mergeCharFormat(fmt)
                heading_index += 1
            block = block.next()
        self.editor.setTextCursor(cursor)
        default_format = QTextCharFormat()
        default_format.setFontFamily(body_font)
        default_format.setForeground(QBrush(QColor("#252423")))
        self.editor.setCurrentCharFormat(default_format)
        self.apply_theme_accent(accent)

    def _choose_document_colors(self):
        names = ["Office", "Facet", "Integral", "Ion", "Slice", "Minimalist"]
        current = names.index(self._document_style) if self._document_style in names else 0
        name, accepted = QInputDialog.getItem(
            self, "Theme Colors", "Choose a document color theme:", names, current, False
        )
        if accepted:
            self.apply_document_theme(name)

    def _set_default_document_style(self):
        QSettings("Bravin Evans", "WinWord Desktop").setValue(
            "defaultDocumentStyle", self._document_style
        )
        self.status_bar.showMessage(
            f"{self._document_style} is now the default document style.", 3000
        )

    def apply_named_style(self, *args, **kwargs):
        return self.apply_style(*args, **kwargs)

    def change_font_family(self, *args, **kwargs):
        return self.set_font_family(*args, **kwargs)

    def change_font_size(self, *args, **kwargs):
        return self.set_font_size(*args, **kwargs)

    def insert_hyperlink(self, *args, **kwargs):
        dlg = QDialog(self)
        dlg.setWindowTitle("Insert Hyperlink")
        dlg.resize(420, 150)
        form = QFormLayout(dlg)
        text_edit = QLineEdit(dlg)
        url_edit = QLineEdit(dlg)
        url_edit.setPlaceholderText("https://...")
        selected = self.editor.textCursor().selectedText()
        if selected:
            text_edit.setText(selected)
        form.addRow("Text to display:", text_edit)
        form.addRow("Address:", url_edit)
        buttons = QHBoxLayout()
        ok = QPushButton("OK")
        cancel = QPushButton("Cancel")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; border: none; padding: 5px 14px;")
        buttons.addStretch()
        buttons.addWidget(ok)
        buttons.addWidget(cancel)
        form.addRow(buttons)
        ok.clicked.connect(dlg.accept)
        cancel.clicked.connect(dlg.reject)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        display = text_edit.text().strip()
        url = url_edit.text().strip()
        if not url:
            return
        if not display:
            display = url
        safe_text = html.escape(display)
        safe_url = html.escape(url, quote=True)
        self.editor.textCursor().insertHtml(
            f"<a href=\"{safe_url}\" style=\"color:{'#2B579A'}; text-decoration:underline;\">{safe_text}</a>"
        )

    def insert_page_number(self, *args, **kwargs):
        return self.insert_page_number_to_footer(*args, **kwargs)

    def toggle_bullets(self, *args, **kwargs):
        self.toggle_list(QTextListFormat.Style.ListDisc)

    def toggle_columns(self, *args, **kwargs):
        return self.cycle_columns(*args, **kwargs)

    def toggle_numbering(self, *args, **kwargs):
        self.toggle_list(QTextListFormat.Style.ListDecimal)


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("Microsoft Word")
    win = WinWordMainWindow()
    if len(sys.argv) > 1:
        arg = sys.argv[1]
        if arg == "--sample":
            win.load_sample_document()
        elif os.path.exists(arg):
            win.open_path(arg)
    win.show()
    sys.exit(app.exec())




if __name__ == "__main__":
    main()
