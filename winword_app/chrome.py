from PyQt6.QtCore import Qt, QSize, QPoint, QEasingCurve, QPropertyAnimation, pyqtSignal
from PyQt6.QtGui import QFont, QColor, QFontMetrics
from PyQt6.QtWidgets import (
    QWidget, QHBoxLayout, QLabel, QToolButton, QLineEdit, QSizePolicy,
    QFrame, QListWidget, QListWidgetItem, QGraphicsDropShadowEffect, QComboBox, QSpinBox
)
from .icons import fluent_icon


class ElidedLabel(QLabel):
    def __init__(self, text: str, parent=None):
        super().__init__(parent)
        self._full_text = text
        QLabel.setText(self, text)

    def setFullText(self, text: str):
        self._full_text = text
        self._update_elision()

    def setText(self, text: str):
        self._full_text = text
        self._update_elision()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._update_elision()

    def _update_elision(self):
        metrics = QFontMetrics(self.font())
        QLabel.setText(
            self,
            metrics.elidedText(self._full_text, Qt.TextElideMode.ElideRight, self.width()),
        )


class OfficeTitleBar(QWidget):
    """Frameless Office 365/2021 #2B579A Title Bar with AutoSave, QAT, centered Search pill, BK badge, and window controls."""

    commandTriggered = pyqtSignal(str)

    def __init__(self, main_window, callbacks: dict, parent=None):
        super().__init__(parent)
        self.main_window = main_window
        self.callbacks = callbacks
        self._drag_offset: QPoint | None = None
        self.setFixedHeight(40)
        self.setStyleSheet("background-color: #2B579A; color: #FFFFFF;")

        hl = QHBoxLayout(self)
        hl.setContentsMargins(10, 0, 0, 0)
        hl.setSpacing(6)

        badge = QLabel("W")
        badge.setFixedSize(22, 22)
        badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        badge.setStyleSheet(
            "background-color: #185ABD; color: #FFFFFF; font-weight: bold; "
            "font-size: 12px; border-radius: 3px; border: 1px solid #69AFE5;"
        )
        hl.addWidget(badge)

        autosave_lbl = QLabel("AutoSave")
        autosave_lbl.setStyleSheet("color: #F3F2F1; font-size: 11px; padding-left: 4px;")
        hl.addWidget(autosave_lbl)

        self.autosave_btn = QToolButton()
        self.autosave_btn.setCheckable(True)
        self.autosave_btn.setChecked(True)
        self.autosave_btn.setText("On")
        self.autosave_btn.setFixedSize(40, 18)
        self.autosave_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.autosave_btn.setStyleSheet("""
            QToolButton {
                background-color: #185ABD; color: #FFFFFF; border: 1px solid #8AB4F8;
                border-radius: 9px; font-size: 10px; font-weight: bold; padding: 0 4px;
            }
            QToolButton:!checked {
                background-color: #1E3F72; color: #C8C6C4; border: 1px solid #605E5C;
            }
        """)
        self.autosave_btn.toggled.connect(lambda on: self.autosave_btn.setText("On" if on else "Off"))
        hl.addWidget(self.autosave_btn)

        for svg_key, tip, fn_key in [
            ("save", "Save (Ctrl+S)", "save"),
            ("undo", "Undo (Ctrl+Z)", "undo"),
            ("redo", "Redo (Ctrl+Y)", "redo"),
            ("print", "Print (Ctrl+P)", "print"),
        ]:
            b = QToolButton()
            b.setIcon(fluent_icon(svg_key, "#FFFFFF", 16))
            b.setIconSize(QSize(16, 16))
            b.setToolTip(tip)
            b.setFixedSize(26, 26)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setStyleSheet("""
                QToolButton { background: transparent; border: none; border-radius: 3px; }
                QToolButton:hover { background-color: #3E6DB5; }
            """)
            if fn_key in callbacks:
                b.clicked.connect(callbacks[fn_key])
            hl.addWidget(b)

        self.title_label = ElidedLabel("Document1 - Word")
        self.title_label.setStyleSheet("color: #FFFFFF; font-size: 12px; font-weight: 600; padding-left: 8px;")
        self.title_label.setMaximumWidth(200)
        self.title_label.setMinimumWidth(60)
        self.title_label.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        hl.addWidget(self.title_label)

        hl.addStretch(1)

        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText("Search (Alt+Q)")
        self.search_box.setMinimumWidth(180)
        self.search_box.setMaximumWidth(280)
        self.search_box.setFixedHeight(26)
        self.search_box.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.search_box.setStyleSheet("""
            QLineEdit {
                background-color: #FFFFFF;
                color: #605E5C;
                border: 1px solid #8A8886;
                border-radius: 4px;
                padding: 2px 8px;
                font-size: 12px;
            }
            QLineEdit:focus {
                background-color: #FFFFFF;
                border: 1px solid #605E5C;
            }
        """)
        self.search_box.addAction(
            fluent_icon("find", "#605E5C", 16),
            QLineEdit.ActionPosition.LeadingPosition,
        )
        self.search_box.textChanged.connect(self._on_search_text)
        self.search_box.returnPressed.connect(self._execute_top_command)
        hl.addWidget(self.search_box)

        hl.addStretch(1)

        # User Profile Avatar Circle ("BK") matching Office 365 top-right bar
        user_badge = QLabel("BK")
        user_badge.setFixedSize(24, 24)
        user_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        user_badge.setToolTip("Bravin Kiplagat (@bravinevans)")
        user_badge.setStyleSheet(
            "background-color: #185ABD; color: #FFFFFF; font-size: 10px; font-weight: bold; "
            "border-radius: 12px; border: 1px solid #8AB4F8; margin-right: 6px;"
        )
        hl.addWidget(user_badge)
        self.user_badge = user_badge

        self.btn_min = QToolButton()
        self.btn_min.setIcon(fluent_icon("window_minimize", "#FFFFFF", 16))
        self.btn_min.setIconSize(QSize(16, 16))
        self.btn_min.setToolTip("Minimize")
        self.btn_min.setFixedSize(46, 40)
        self.btn_min.setStyleSheet("QToolButton { background: transparent; color: #FFFFFF; border: none; font-size: 12px; } QToolButton:hover { background: #3E6DB5; }")
        self.btn_min.clicked.connect(main_window.showMinimized)
        hl.addWidget(self.btn_min)

        self.btn_max = QToolButton()
        self.btn_max.setIcon(fluent_icon("window_maximize", "#FFFFFF", 16))
        self.btn_max.setIconSize(QSize(16, 16))
        self.btn_max.setToolTip("Maximize / Restore")
        self.btn_max.setFixedSize(46, 40)
        self.btn_max.setStyleSheet("QToolButton { background: transparent; color: #FFFFFF; border: none; font-size: 12px; } QToolButton:hover { background: #3E6DB5; }")
        self.btn_max.clicked.connect(self._toggle_maximize)
        hl.addWidget(self.btn_max)

        self.btn_close = QToolButton()
        self.btn_close.setIcon(fluent_icon("window_close", "#FFFFFF", 16))
        self.btn_close.setIconSize(QSize(16, 16))
        self.btn_close.setToolTip("Close")
        self.btn_close.setFixedSize(46, 40)
        self.btn_close.setStyleSheet("QToolButton { background: transparent; color: #FFFFFF; border: none; font-size: 12px; } QToolButton:hover { background: #E81123; }")
        self.btn_close.clicked.connect(main_window.close)
        hl.addWidget(self.btn_close)

        self.cmd_popup = QListWidget(main_window)
        self.cmd_popup.setFixedWidth(360)
        self.cmd_popup.setMaximumHeight(220)
        self.cmd_popup.hide()
        self.cmd_popup.setStyleSheet("""
            QListWidget {
                background-color: #FFFFFF; color: #252423;
                border: 1px solid #C8C6C4; border-radius: 4px; font-size: 12px; padding: 3px;
            }
            QListWidget::item { padding: 6px 10px; border-radius: 3px; }
            QListWidget::item:selected, QListWidget::item:hover { background-color: #E1DFDD; color: #2B579A; }
        """)
        self.cmd_popup.itemClicked.connect(self._on_item_clicked)

        self._commands = [
            ("Font Settings Dialog", "font_dialog"),
            ("Paragraph Settings Dialog", "para_dialog"),
            ("Page Setup & Margins", "page_setup"),
            ("Insert Table", "insert_table"),
            ("Insert Picture", "insert_image"),
            ("Insert Equation", "insert_equation"),
            ("Insert Chart", "insert_chart"),
            ("Find & Replace (Ctrl+H)", "find_replace"),
            ("Word Count & Statistics", "word_count"),
            ("Toggle Focus Mode", "focus_mode"),
            ("Toggle Dark Canvas", "dark_canvas"),
            ("Open Macro Scripting IDE", "macro_ide"),
            ("Select Mail Merge Recipients", "mail_merge"),
        ]

    def _on_search_text(self, txt: str):
        q = txt.strip().lower()
        if not q:
            self.cmd_popup.hide()
            return
        self.cmd_popup.clear()
        for label, key in self._commands:
            if q in label.lower():
                it = QListWidgetItem(f"⚡  {label}")
                it.setData(Qt.ItemDataRole.UserRole, key)
                self.cmd_popup.addItem(it)
        it_find = QListWidgetItem(f"🔍  Find \"{txt.strip()}\" in document")
        it_find.setData(Qt.ItemDataRole.UserRole, f"find_text:{txt.strip()}")
        self.cmd_popup.addItem(it_find)

        pos = self.search_box.mapTo(self.main_window, QPoint(0, self.search_box.height() + 2))
        self.cmd_popup.move(pos)
        self.cmd_popup.raise_()
        self.cmd_popup.show()

    def _on_item_clicked(self, item: QListWidgetItem):
        key = item.data(Qt.ItemDataRole.UserRole)
        self.cmd_popup.hide()
        self.search_box.clear()
        if key:
            self.commandTriggered.emit(str(key))

    def _execute_top_command(self):
        if self.cmd_popup.count() > 0:
            self._on_item_clicked(self.cmd_popup.item(0))

    def _toggle_maximize(self):
        if self.main_window.isMaximized():
            self.main_window.showNormal()
            self.btn_max.setIcon(fluent_icon("window_maximize", "#FFFFFF", 16))
        else:
            self.main_window.showMaximized()
            self.btn_max.setIcon(fluent_icon("window_restore", "#FFFFFF", 16))

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            self._toggle_maximize()

    def mousePressEvent(self, event):
        if event.button() == Qt.MouseButton.LeftButton:
            wh = self.main_window.windowHandle()
            if wh is not None and wh.startSystemMove():
                return
            self._drag_offset = event.globalPosition().toPoint() - self.main_window.frameGeometry().topLeft()

    def mouseMoveEvent(self, event):
        if self._drag_offset is not None and (event.buttons() & Qt.MouseButton.LeftButton):
            self.main_window.move(event.globalPosition().toPoint() - self._drag_offset)

    def mouseReleaseEvent(self, event):
        self._drag_offset = None


class MiniSelectionToolbar(QFrame):
    """Office 365 floating Mini Toolbar appearing directly above highlighted text."""

    def __init__(self, main_window, parent=None):
        super().__init__(parent or main_window)
        self.main_window = main_window
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setStyleSheet("""
            MiniSelectionToolbar {
                background-color: #FFFFFF;
                border: 1px solid #C8C6C4;
                border-radius: 6px;
            }
            QToolButton {
                background: transparent;
                border: 1px solid transparent;
                border-radius: 3px;
                color: #252423;
                padding: 3px 5px;
                min-width: 24px;
                min-height: 24px;
            }
            QToolButton:hover {
                background-color: #EDEBE9;
                border: 1px solid #D2D0CE;
            }
        """)
        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(14)
        shadow.setOffset(0, 3)
        shadow.setColor(QColor(0, 0, 0, 45))
        self.setGraphicsEffect(shadow)
        self._position_animation = QPropertyAnimation(self, b"pos", self)
        self._position_animation.setDuration(100)
        self._position_animation.setEasingCurve(QEasingCurve.Type.OutCubic)

        hl = QHBoxLayout(self)
        hl.setContentsMargins(6, 4, 6, 4)
        hl.setSpacing(2)

        self.font_combo = QComboBox()
        self.font_combo.setEditable(True)
        self.font_combo.addItems(["Calibri", "Carlito", "Liberation Sans", "DejaVu Sans", "Georgia", "JetBrains Mono"])
        self.font_combo.setCurrentText("Calibri")
        self.font_combo.setFixedSize(112, 25)
        self.font_combo.setToolTip("Font")
        self.font_combo.currentTextChanged.connect(main_window.change_font_family)
        hl.addWidget(self.font_combo)

        self.font_size = QSpinBox()
        self.font_size.setRange(6, 144)
        self.font_size.setValue(11)
        self.font_size.setFixedSize(52, 25)
        self.font_size.setToolTip("Font Size")
        self.font_size.valueChanged.connect(main_window.change_font_size)
        hl.addWidget(self.font_size)

        for svg_name, tip, slot in [
            ("bold", "Bold (Ctrl+B)", lambda: main_window.toggle_bold()),
            ("italic", "Italic (Ctrl+I)", lambda: main_window.toggle_italic()),
            ("underline", "Underline (Ctrl+U)", lambda: main_window.toggle_underline()),
            ("highlight", "Highlight Color", lambda: main_window.pick_highlight_color()),
            ("fontcolor", "Font Color", lambda: main_window.pick_font_color()),
            ("bullets", "Bullets", lambda: main_window.toggle_bullets()),
        ]:
            b = QToolButton()
            b.setIcon(fluent_icon(svg_name, "#323130", 14))
            b.setIconSize(QSize(14, 14))
            b.setToolTip(tip)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(slot)
            hl.addWidget(b)

        comment_btn = QToolButton()
        comment_btn.setIcon(fluent_icon("comment", "#2B579A", 16))
        comment_btn.setIconSize(QSize(16, 16))
        comment_btn.setToolTip("New Comment")
        comment_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        comment_btn.clicked.connect(main_window.start_new_comment)
        hl.addWidget(comment_btn)

        self.adjustSize()
        self.hide()

    def update_for_editor(self, editor):
        cur = editor.textCursor()
        if not cur.hasSelection() or not cur.selectedText().strip():
            self._position_animation.stop()
            self.hide()
            return
        char_format = cur.charFormat()
        family = char_format.fontFamily()
        self.font_combo.blockSignals(True)
        self.font_combo.setCurrentText(family or "Calibri")
        self.font_combo.blockSignals(False)
        point_size = char_format.fontPointSize()
        if point_size:
            self.font_size.blockSignals(True)
            self.font_size.setValue(round(point_size))
            self.font_size.blockSignals(False)
        crect = editor.cursorRect(cur)
        top_left = editor.viewport().mapTo(self.main_window, crect.topLeft())
        x = max(12, min(self.main_window.width() - self.width() - 12, top_left.x() - 40))
        y = max(44, top_left.y() - self.height() - 10)
        self._position_animation.stop()
        if not self.isVisible():
            self.move(x, y + 6)
        self.raise_()
        self.show()
        self._position_animation.setStartValue(self.pos())
        self._position_animation.setEndValue(QPoint(x, y))
        self._position_animation.start()
