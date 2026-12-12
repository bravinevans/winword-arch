import shutil
import subprocess
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QTextCursor
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton, QTextEdit,
    QListWidget, QListWidgetItem, QDockWidget, QWidget, QLineEdit, QMessageBox
)


class NavigationPaneDock(QDockWidget):
    """Word Navigation Pane with live Headings outline and Search Results."""

    def __init__(self, editor, parent=None):
        super().__init__("Navigation", parent)
        self.editor = editor
        self.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        self.setMinimumWidth(220)

        root = QWidget()
        vl = QVBoxLayout(root)
        vl.setContentsMargins(8, 8, 8, 8)
        vl.setSpacing(6)

        self.search_ed = QLineEdit()
        self.search_ed.setPlaceholderText("Search document…")
        self.search_ed.returnPressed.connect(self._search)
        vl.addWidget(self.search_ed)

        btn_refresh = QPushButton("Refresh Headings Outline")
        btn_refresh.clicked.connect(self.refresh_headings)
        vl.addWidget(btn_refresh)

        self.list_w = QListWidget()
        self.list_w.itemClicked.connect(self._jump)
        vl.addWidget(self.list_w)
        self.setWidget(root)

    def refresh_headings(self):
        self.list_w.clear()
        doc = self.editor.document()
        blk = doc.begin()
        while blk.isValid():
            fmt = blk.blockFormat()
            txt = blk.text().strip()
            if txt and (fmt.headingLevel() > 0 or fmt.topMargin() >= 10):
                indent = "  " * max(0, fmt.headingLevel() - 1)
                it = QListWidgetItem(f"{indent}{txt[:54]}")
                it.setData(Qt.ItemDataRole.UserRole, blk.position())
                self.list_w.addItem(it)
            blk = blk.next()

    def _search(self):
        q = self.search_ed.text().strip()
        if not q:
            self.refresh_headings()
            return
        self.list_w.clear()
        full = self.editor.toPlainText()
        low = full.lower()
        ql = q.lower()
        pos = 0
        while True:
            idx = low.find(ql, pos)
            if idx == -1:
                break
            snippet = full[max(0, idx - 18):min(len(full), idx + len(q) + 28)].replace("\n", " ")
            it = QListWidgetItem(f"…{snippet}…")
            it.setData(Qt.ItemDataRole.UserRole, idx)
            self.list_w.addItem(it)
            pos = idx + len(q)

    def _jump(self, item: QListWidgetItem):
        pos = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(pos, int):
            cur = self.editor.textCursor()
            cur.setPosition(min(pos, max(0, self.editor.document().characterCount() - 1)))
            self.editor.setTextCursor(cur)
            self.editor.setFocus()


class CommentsAndReviewDock(QDockWidget):
    """Margin Comment threads and Track Changes Reviewing Pane."""

    def __init__(self, editor, parent=None):
        super().__init__("Comments & Revisions", parent)
        self.editor = editor
        self.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea | Qt.DockWidgetArea.RightDockWidgetArea)
        self.setMinimumWidth(240)

        root = QWidget()
        vl = QVBoxLayout(root)
        vl.setContentsMargins(8, 8, 8, 8)
        vl.setSpacing(6)

        self.comment_input = QLineEdit()
        self.comment_input.setPlaceholderText("New comment on selection…")
        b_add = QPushButton("Add Comment")
        b_add.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 4px 10px; border: none; border-radius: 3px;")
        b_add.clicked.connect(self.add_comment)
        vl.addWidget(self.comment_input)
        vl.addWidget(b_add)

        self.list_w = QListWidget()
        self.list_w.itemClicked.connect(self._jump)
        vl.addWidget(self.list_w)

        row = QHBoxLayout()
        b_res = QPushButton("Resolve / Delete")
        b_res.clicked.connect(self._delete_selected)
        row.addWidget(b_res)
        vl.addLayout(row)
        self.setWidget(root)

    def add_comment(self):
        txt = self.comment_input.text().strip()
        if not txt:
            return
        cur = self.editor.textCursor()
        anchor = cur.selectedText().strip()[:24] or "Cursor"
        it = QListWidgetItem(f"[{anchor}] {txt}")
        it.setData(Qt.ItemDataRole.UserRole, cur.position())
        self.list_w.addItem(it)
        self.comment_input.clear()

    def _jump(self, item: QListWidgetItem):
        pos = item.data(Qt.ItemDataRole.UserRole)
        if isinstance(pos, int):
            cur = self.editor.textCursor()
            cur.setPosition(min(pos, max(0, self.editor.document().characterCount() - 1)))
            self.editor.setTextCursor(cur)

    def _delete_selected(self):
        row = self.list_w.currentRow()
        if row >= 0:
            self.list_w.takeItem(row)


class MacroScriptIDEDialog(QDialog):
    """Developer Tab Python DOM Scripting IDE & Macro Runner exposing `doc` and `editor`."""

    SAMPLE_SCRIPT = (
        "# WinWord Python DOM Automation API\n"
        "# Available objects: window, editor, doc (QTextDocument)\n"
        "cur = editor.textCursor()\n"
        "cur.movePosition(cur.MoveOperation.End)\n"
        "cur.insertBlock()\n"
        "cur.insertText('Automated summary generated via WinWord Developer Macro.')\n"
    )

    def __init__(self, main_window, parent=None):
        super().__init__(parent)
        self.main_window = main_window
        self.setWindowTitle("WinWord Developer — Python DOM Macro IDE")
        self.resize(580, 400)
        vl = QVBoxLayout(self)

        self.code_ed = QTextEdit(self.SAMPLE_SCRIPT)
        self.code_ed.setStyleSheet("font-family: 'JetBrains Mono', monospace; font-size: 12px; background: #1E1E1E; color: #D4D4D4;")
        vl.addWidget(self.code_ed)

        row = QHBoxLayout()
        row.addStretch()
        b_run = QPushButton("▶ Run Macro")
        b_run.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 18px; border: none; border-radius: 3px; font-weight: bold;")
        b_run.clicked.connect(self._run)
        row.addWidget(b_run)
        vl.addLayout(row)

    def _run(self):
        env = {
            "window": self.main_window,
            "editor": self.main_window.editor,
            "doc": self.main_window.editor.document(),
            "QTextCursor": QTextCursor,
        }
        try:
            exec(self.code_ed.toPlainText(), env)
            QMessageBox.information(self, "Macro Execution", "Macro completed successfully.")
        except Exception as exc:
            QMessageBox.critical(self, "Macro Error", str(exc))


def read_aloud_text(text: str) -> bool:
    """Speaks selected or full document text via espeak-ng or spd-say on Arch Linux."""
    clean = text.strip()
    if not clean:
        return False
    for cmd_name in ("spd-say", "espeak-ng", "espeak"):
        exe = shutil.which(cmd_name)
        if exe:
            subprocess.Popen([exe, clean[:2000]])
            return True
    return False
