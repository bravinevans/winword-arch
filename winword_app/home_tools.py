import re
from PyQt6.QtCore import Qt
from PyQt6.QtGui import (
    QFont, QColor, QTextCharFormat, QTextBlockFormat, QTextListFormat,
    QTextCursor, QTextOption, QBrush
)
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QComboBox, QSpinBox,
    QDoubleSpinBox, QCheckBox, QPushButton, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QColorDialog, QWidget, QDockWidget, QTabWidget, QGroupBox,
    QMessageBox
)


class ClipboardHistoryDock(QDockWidget):
    """Office Clipboard pane storing up to 24 copied items with Paste All / Clear All."""

    def __init__(self, on_paste_text, parent=None):
        super().__init__("Clipboard", parent)
        self.on_paste_text = on_paste_text
        self.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        self.setMinimumWidth(230)

        root = QWidget()
        vl = QVBoxLayout(root)
        vl.setContentsMargins(8, 8, 8, 8)
        vl.setSpacing(6)

        top = QHBoxLayout()
        btn_paste_all = QPushButton("Paste All")
        btn_paste_all.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 4px 10px; border: none; border-radius: 3px;")
        btn_paste_all.clicked.connect(self._paste_all)
        btn_clear = QPushButton("Clear All")
        btn_clear.clicked.connect(self._clear_all)
        top.addWidget(btn_paste_all)
        top.addWidget(btn_clear)
        vl.addLayout(top)

        self.list_w = QListWidget()
        self.list_w.itemDoubleClicked.connect(lambda it: self.on_paste_text(it.data(Qt.ItemDataRole.UserRole)))
        vl.addWidget(self.list_w)

        hint = QLabel("Double-click any entry to paste at cursor.")
        hint.setStyleSheet("color: #605E5C; font-size: 10px;")
        vl.addWidget(hint)
        self.setWidget(root)

    def push_item(self, text: str):
        clean = text.strip()
        if not clean:
            return
        if self.list_w.count() > 0 and self.list_w.item(0).data(Qt.ItemDataRole.UserRole) == text:
            return
        preview = clean.replace("\n", " ")[:64] + ("…" if len(clean) > 64 else "")
        item = QListWidgetItem(preview)
        item.setData(Qt.ItemDataRole.UserRole, text)
        self.list_w.insertItem(0, item)
        while self.list_w.count() > 24:
            self.list_w.takeItem(self.list_w.count() - 1)

    def _paste_all(self):
        items = [self.list_w.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.list_w.count() - 1, -1, -1)]
        if items:
            self.on_paste_text("\n".join(items))

    def _clear_all(self):
        self.list_w.clear()


class FontSettingsDialog(QDialog):
    """Full Word Font dialog: family, style, size, underline style/color, effects, and kerning."""

    def __init__(self, current_fmt: QTextCharFormat, on_apply, parent=None):
        super().__init__(parent)
        self.on_apply = on_apply
        self.setWindowTitle("Font")
        self.resize(440, 390)
        self._fg = current_fmt.foreground().color() if current_fmt.foreground().style() != Qt.BrushStyle.NoBrush else QColor("#000000")
        self._ul_color = current_fmt.underlineColor() if current_fmt.underlineColor().isValid() else QColor("#2B579A")

        vl = QVBoxLayout(self)
        form = QFormLayout()

        self.font_cb = QComboBox()
        self.font_cb.addItems(["Carlito", "Calibri", "Liberation Sans", "DejaVu Sans", "Liberation Serif", "Georgia", "JetBrains Mono"])
        if current_fmt.fontFamilies():
            self.font_cb.setCurrentText(str(current_fmt.fontFamilies()[0]))
        form.addRow("Font:", self.font_cb)

        self.size_sb = QSpinBox()
        self.size_sb.setRange(6, 144)
        self.size_sb.setValue(int(current_fmt.fontPointSize() or 11))
        form.addRow("Size:", self.size_sb)

        self.ul_style = QComboBox()
        self.ul_style.addItems(["None", "Single", "Dash", "Dot", "DashDot", "Wave"])
        form.addRow("Underline style:", self.ul_style)

        color_row = QHBoxLayout()
        btn_fg = QPushButton("Font Color…")
        btn_fg.clicked.connect(self._pick_fg)
        btn_ul = QPushButton("Underline Color…")
        btn_ul.clicked.connect(self._pick_ul)
        color_row.addWidget(btn_fg)
        color_row.addWidget(btn_ul)
        form.addRow("Colors:", color_row)

        self.spacing_sb = QDoubleSpinBox()
        self.spacing_sb.setRange(50.0, 300.0)
        self.spacing_sb.setValue(current_fmt.fontLetterSpacing() or 100.0)
        self.spacing_sb.setSuffix(" %")
        form.addRow("Character spacing:", self.spacing_sb)

        vl.addLayout(form)

        fx_box = QGroupBox("Effects")
        fx_l = QHBoxLayout(fx_box)
        self.chk_strike = QCheckBox("Strikethrough")
        self.chk_strike.setChecked(current_fmt.fontStrikeOut())
        self.chk_sub = QCheckBox("Subscript")
        self.chk_sub.setChecked(current_fmt.verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSubScript)
        self.chk_sup = QCheckBox("Superscript")
        self.chk_sup.setChecked(current_fmt.verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSuperScript)
        self.chk_caps = QCheckBox("All Caps")
        self.chk_caps.setChecked(current_fmt.fontCapitalization() == QFont.Capitalization.AllUppercase)
        self.chk_scaps = QCheckBox("Small Caps")
        self.chk_scaps.setChecked(current_fmt.fontCapitalization() == QFont.Capitalization.SmallCaps)
        for w in (self.chk_strike, self.chk_sub, self.chk_sup, self.chk_caps, self.chk_scaps):
            fx_l.addWidget(w)
        vl.addWidget(fx_box)

        btns = QHBoxLayout()
        btns.addStretch()
        ok = QPushButton("OK")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 18px; border: none; border-radius: 3px;")
        ok.clicked.connect(self._submit)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        btns.addWidget(cancel)
        btns.addWidget(ok)
        vl.addLayout(btns)

    def _pick_fg(self):
        c = QColorDialog.getColor(self._fg, self, "Font Color")
        if c.isValid():
            self._fg = c

    def _pick_ul(self):
        c = QColorDialog.getColor(self._ul_color, self, "Underline Color")
        if c.isValid():
            self._ul_color = c

    def _submit(self):
        fmt = QTextCharFormat()
        fmt.setFontFamilies([self.font_cb.currentText()])
        fmt.setFontPointSize(float(self.size_sb.value()))
        fmt.setForeground(QBrush(self._fg))
        fmt.setFontStrikeOut(self.chk_strike.isChecked())
        fmt.setFontLetterSpacing(self.spacing_sb.value())

        ul_map = {
            "None": QTextCharFormat.UnderlineStyle.NoUnderline,
            "Single": QTextCharFormat.UnderlineStyle.SingleUnderline,
            "Dash": QTextCharFormat.UnderlineStyle.DashUnderline,
            "Dot": QTextCharFormat.UnderlineStyle.DotLine,
            "DashDot": QTextCharFormat.UnderlineStyle.DashDotLine,
            "Wave": QTextCharFormat.UnderlineStyle.WaveUnderline,
        }
        fmt.setUnderlineStyle(ul_map[self.ul_style.currentText()])
        fmt.setUnderlineColor(self._ul_color)

        if self.chk_sub.isChecked():
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript)
        elif self.chk_sup.isChecked():
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript)
        else:
            fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignNormal)

        if self.chk_caps.isChecked():
            fmt.setFontCapitalization(QFont.Capitalization.AllUppercase)
        elif self.chk_scaps.isChecked():
            fmt.setFontCapitalization(QFont.Capitalization.SmallCaps)
        else:
            fmt.setFontCapitalization(QFont.Capitalization.MixedCase)

        self.on_apply(fmt)
        self.accept()


class ParagraphSettingsDialog(QDialog):
    """Full Word Paragraph dialog: alignment, LTR/RTL direction, indents, before/after spacing, line height."""

    def __init__(self, current_bfmt: QTextBlockFormat, on_apply, parent=None):
        super().__init__(parent)
        self.on_apply = on_apply
        self.setWindowTitle("Paragraph")
        self.resize(410, 340)
        vl = QVBoxLayout(self)
        form = QFormLayout()

        self.align_cb = QComboBox()
        self.align_cb.addItems(["Left", "Centered", "Right", "Justified"])
        form.addRow("Alignment:", self.align_cb)

        self.dir_cb = QComboBox()
        self.dir_cb.addItems(["Left-to-Right (LTR)", "Right-to-Left (RTL)"])
        form.addRow("Direction:", self.dir_cb)

        self.left_ind = QDoubleSpinBox()
        self.left_ind.setRange(0.0, 300.0)
        self.left_ind.setValue(current_bfmt.leftMargin())
        self.left_ind.setSuffix(" pt")
        form.addRow("Left indentation:", self.left_ind)

        self.right_ind = QDoubleSpinBox()
        self.right_ind.setRange(0.0, 300.0)
        self.right_ind.setValue(current_bfmt.rightMargin())
        self.right_ind.setSuffix(" pt")
        form.addRow("Right indentation:", self.right_ind)

        self.first_ind = QDoubleSpinBox()
        self.first_ind.setRange(-100.0, 200.0)
        self.first_ind.setValue(current_bfmt.textIndent())
        self.first_ind.setSuffix(" pt")
        form.addRow("First line / Hanging:", self.first_ind)

        self.space_before = QDoubleSpinBox()
        self.space_before.setRange(0.0, 120.0)
        self.space_before.setValue(current_bfmt.topMargin())
        self.space_before.setSuffix(" pt")
        form.addRow("Spacing Before:", self.space_before)

        self.space_after = QDoubleSpinBox()
        self.space_after.setRange(0.0, 120.0)
        self.space_after.setValue(current_bfmt.bottomMargin())
        self.space_after.setSuffix(" pt")
        form.addRow("Spacing After:", self.space_after)

        self.line_mult = QDoubleSpinBox()
        self.line_mult.setRange(1.0, 3.0)
        self.line_mult.setSingleStep(0.15)
        self.line_mult.setValue(1.15)
        form.addRow("Line spacing (multiple):", self.line_mult)

        vl.addLayout(form)
        btns = QHBoxLayout()
        btns.addStretch()
        ok = QPushButton("OK")
        ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 18px; border: none; border-radius: 3px;")
        ok.clicked.connect(self._submit)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        btns.addWidget(cancel)
        btns.addWidget(ok)
        vl.addLayout(btns)

    def _submit(self):
        bfmt = QTextBlockFormat()
        amap = {
            "Left": Qt.AlignmentFlag.AlignLeft,
            "Centered": Qt.AlignmentFlag.AlignCenter,
            "Right": Qt.AlignmentFlag.AlignRight,
            "Justified": Qt.AlignmentFlag.AlignJustify,
        }
        bfmt.setAlignment(amap[self.align_cb.currentText()])
        bfmt.setLayoutDirection(
            Qt.LayoutDirection.RightToLeft if "RTL" in self.dir_cb.currentText() else Qt.LayoutDirection.LeftToRight
        )
        bfmt.setLeftMargin(self.left_ind.value())
        bfmt.setRightMargin(self.right_ind.value())
        bfmt.setTextIndent(self.first_ind.value())
        bfmt.setTopMargin(self.space_before.value())
        bfmt.setBottomMargin(self.space_after.value())
        bfmt.setLineHeight(self.line_mult.value() * 100.0, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        self.on_apply(bfmt)
        self.accept()


class AdvancedFindReplaceDialog(QDialog):
    """Word Find, Replace (with Regex/Wildcards), and Go To Page/Heading/Bookmark."""

    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("Find and Replace")
        self.resize(470, 290)
        vl = QVBoxLayout(self)

        tabs = QTabWidget()
        # Tab 1: Find & Replace
        fr_w = QWidget()
        fr_l = QFormLayout(fr_w)
        self.find_ed = QLineEdit()
        self.repl_ed = QLineEdit()
        self.chk_case = QCheckBox("Match case")
        self.chk_word = QCheckBox("Find whole words only")
        self.chk_regex = QCheckBox("Use wildcards / regular expressions")
        fr_l.addRow("Find what:", self.find_ed)
        fr_l.addRow("Replace with:", self.repl_ed)
        fr_l.addRow("", self.chk_case)
        fr_l.addRow("", self.chk_word)
        fr_l.addRow("", self.chk_regex)

        btn_row = QHBoxLayout()
        b_next = QPushButton("Find Next")
        b_next.clicked.connect(self._find_next)
        b_rep = QPushButton("Replace")
        b_rep.clicked.connect(self._replace_one)
        b_all = QPushButton("Replace All")
        b_all.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 5px 12px; border: none; border-radius: 3px;")
        b_all.clicked.connect(self._replace_all)
        btn_row.addWidget(b_next)
        btn_row.addWidget(b_rep)
        btn_row.addWidget(b_all)
        fr_l.addRow(btn_row)
        tabs.addTab(fr_w, "Find && Replace")

        # Tab 2: Go To
        gt_w = QWidget()
        gt_l = QFormLayout(gt_w)
        self.goto_target = QComboBox()
        self.goto_target.addItems(["Page", "Line", "Heading"])
        self.goto_val = QLineEdit("1")
        b_go = QPushButton("Go To")
        b_go.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 5px 14px; border: none; border-radius: 3px;")
        b_go.clicked.connect(self._go_to)
        gt_l.addRow("Go to what:", self.goto_target)
        gt_l.addRow("Enter number / text:", self.goto_val)
        gt_l.addRow("", b_go)
        tabs.addTab(gt_w, "Go To")

        vl.addWidget(tabs)

    def _find_next(self) -> bool:
        pat = self.find_ed.text()
        if not pat:
            return False
        if self.chk_regex.isChecked():
            flags = 0 if self.chk_case.isChecked() else re.IGNORECASE
            rx = re.compile(pat, flags)
            text = self.editor.toPlainText()
            start = self.editor.textCursor().selectionEnd()
            m = rx.search(text, start) or rx.search(text, 0)
            if m:
                cur = self.editor.textCursor()
                cur.setPosition(m.start())
                cur.setPosition(m.end(), QTextCursor.MoveMode.KeepAnchor)
                self.editor.setTextCursor(cur)
                return True
            return False
        from PyQt6.QtGui import QTextDocument
        qflags = QTextDocument.FindFlag(0)
        if self.chk_case.isChecked():
            qflags |= QTextDocument.FindFlag.FindCaseSensitively
        if self.chk_word.isChecked():
            qflags |= QTextDocument.FindFlag.FindWholeWords
        found = self.editor.find(pat, qflags)
        if not found:
            cur = self.editor.textCursor()
            cur.movePosition(QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(cur)
            found = self.editor.find(pat, qflags)
        return found

    def _replace_one(self):
        cur = self.editor.textCursor()
        if cur.hasSelection():
            cur.insertText(self.repl_ed.text())
        self._find_next()

    def _replace_all(self):
        pat = self.find_ed.text()
        rep = self.repl_ed.text()
        if not pat:
            return
        cur = self.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.Start)
        self.editor.setTextCursor(cur)
        count = 0
        while self._find_next():
            self.editor.textCursor().insertText(rep)
            count += 1
            if count > 5000:
                break
        QMessageBox.information(self, "Replace All", f"Replaced {count} occurrence(s).")

    def _go_to(self):
        kind = self.goto_target.currentText()
        val = self.goto_val.text().strip()
        if kind == "Line" and val.isdigit():
            blk = self.editor.document().findBlockByNumber(max(0, int(val) - 1))
            if blk.isValid():
                self.editor.setTextCursor(QTextCursor(blk))
        elif kind == "Page" and val.isdigit():
            page_idx = max(1, int(val))
            win = self.window()
            if hasattr(win, "scroll_area") and hasattr(win, "page_frame"):
                y = (page_idx - 1) * getattr(win.page_frame, "page_height_px", 1056)
                win.scroll_area.verticalScrollBar().setValue(y)
        elif kind == "Heading" and val:
            self.find_ed.setText(val)
            self._find_next()
