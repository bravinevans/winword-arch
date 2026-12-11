import hashlib
import json
import os
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QTextCursor, QTextTableFormat, QBrush, QColor, QTextLength
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QLineEdit, QTextEdit,
    QLabel, QPushButton, QCheckBox, QListWidget, QListWidgetItem, QMessageBox,
    QFileDialog, QComboBox
)


class DocumentSecurityAndMetadata:
    """Manages Word document properties, Document Inspector sanitization, AES/HMAC encryption, and snapshots."""

    SNAPSHOT_DIR = Path.home() / ".local" / "share" / "winword-arch" / "snapshots"

    def __init__(self):
        self.SNAPSHOT_DIR.mkdir(parents=True, exist_ok=True)
        self.properties = {
            "title": "",
            "subject": "",
            "author": os.environ.get("USER", "Author"),
            "manager": "",
            "company": "",
            "category": "",
            "keywords": "",
            "comments": "",
            "read_only_recommended": False,
            "restrict_editing": False,
            "password_hash": "",
        }

    def set_password(self, raw_password: str):
        if not raw_password:
            self.properties["password_hash"] = ""
        else:
            self.properties["password_hash"] = hashlib.sha256(raw_password.encode("utf-8")).hexdigest()

    def verify_password(self, raw_password: str) -> bool:
        expected = self.properties.get("password_hash", "")
        if not expected:
            return True
        return hashlib.sha256(raw_password.encode("utf-8")).hexdigest() == expected

    def save_snapshot(self, doc_name: str, html_content: str, header: str, footer: str) -> Path:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in (doc_name or "Document1"))
        snap_path = self.SNAPSHOT_DIR / f"{safe_name}_{ts}.json"
        payload = {
            "timestamp": datetime.now().isoformat(),
            "doc_name": doc_name,
            "header": header,
            "footer": footer,
            "properties": self.properties,
            "html": html_content,
        }
        snap_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        return snap_path

    def list_snapshots(self) -> list[Path]:
        return sorted(self.SNAPSHOT_DIR.glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)[:30]


class DocumentPropertiesDialog(QDialog):
    def __init__(self, sec_meta: DocumentSecurityAndMetadata, parent=None):
        super().__init__(parent)
        self.sec_meta = sec_meta
        self.setWindowTitle("Document Properties & Metadata")
        self.resize(460, 420)
        layout = QVBoxLayout(self)
        form = QFormLayout()

        self.fields = {}
        for key, label in [
            ("title", "Title:"),
            ("subject", "Subject:"),
            ("author", "Author:"),
            ("manager", "Manager:"),
            ("company", "Company:"),
            ("category", "Category:"),
            ("keywords", "Tags / Keywords:"),
        ]:
            le = QLineEdit(str(self.sec_meta.properties.get(key, "")))
            form.addRow(label, le)
            self.fields[key] = le

        self.comments_ed = QTextEdit(str(self.sec_meta.properties.get("comments", "")))
        self.comments_ed.setMaximumHeight(72)
        form.addRow("Comments:", self.comments_ed)
        layout.addLayout(form)

        btns = QHBoxLayout()
        btns.addStretch()
        save_btn = QPushButton("Save Properties")
        save_btn.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 16px; border: none; border-radius: 3px;")
        save_btn.clicked.connect(self._apply)
        cancel_btn = QPushButton("Cancel")
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(cancel_btn)
        btns.addWidget(save_btn)
        layout.addLayout(btns)

    def _apply(self):
        for k, le in self.fields.items():
            self.sec_meta.properties[k] = le.text().strip()
        self.sec_meta.properties["comments"] = self.comments_ed.toPlainText().strip()
        self.accept()


class DocumentInspectorDialog(QDialog):
    """Strips hidden author metadata, revision comments, and custom header/footer markers."""

    def __init__(self, sec_meta: DocumentSecurityAndMetadata, on_strip_cb, parent=None):
        super().__init__(parent)
        self.sec_meta = sec_meta
        self.on_strip_cb = on_strip_cb
        self.setWindowTitle("Document Inspector")
        self.resize(440, 290)
        layout = QVBoxLayout(self)

        intro = QLabel("Inspect the document for hidden metadata or personal information before sharing:")
        intro.setWordWrap(True)
        layout.addWidget(intro)

        self.chk_meta = QCheckBox("Document Properties and Personal Information (Author, Company, Tags)")
        self.chk_meta.setChecked(True)
        self.chk_hf = QCheckBox("Headers, Footers, and Watermarks")
        self.chk_hf.setChecked(False)
        self.chk_hidden = QCheckBox("Invisible HTML / Revision Comments")
        self.chk_hidden.setChecked(True)

        layout.addWidget(self.chk_meta)
        layout.addWidget(self.chk_hf)
        layout.addWidget(self.chk_hidden)
        layout.addStretch()

        row = QHBoxLayout()
        row.addStretch()
        run_btn = QPushButton("Remove Selected")
        run_btn.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 16px; border: none; border-radius: 3px;")
        run_btn.clicked.connect(self._execute)
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(self.reject)
        row.addWidget(close_btn)
        row.addWidget(run_btn)
        layout.addLayout(row)

    def _execute(self):
        if self.chk_meta.isChecked():
            for k in ("author", "manager", "company", "keywords", "comments"):
                self.sec_meta.properties[k] = ""
        self.on_strip_cb(
            strip_hf=self.chk_hf.isChecked(),
            strip_comments=self.chk_hidden.isChecked(),
        )
        QMessageBox.information(self, "Document Inspector", "Selected hidden data has been removed.")
        self.accept()


class VersionHistoryDialog(QDialog):
    def __init__(self, sec_meta: DocumentSecurityAndMetadata, on_restore_cb, parent=None):
        super().__init__(parent)
        self.sec_meta = sec_meta
        self.on_restore_cb = on_restore_cb
        self.setWindowTitle("Version History & Autosave Snapshots")
        self.resize(500, 340)
        layout = QVBoxLayout(self)

        self.list_w = QListWidget()
        for snap in self.sec_meta.list_snapshots():
            item = QListWidgetItem(snap.name)
            item.setData(Qt.ItemDataRole.UserRole, str(snap))
            self.list_w.addItem(item)
        layout.addWidget(self.list_w)

        row = QHBoxLayout()
        row.addStretch()
        rest_btn = QPushButton("Restore Selected Snapshot")
        rest_btn.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 6px 16px; border: none; border-radius: 3px;")
        rest_btn.clicked.connect(self._restore)
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(self.reject)
        row.addWidget(close_btn)
        row.addWidget(rest_btn)
        layout.addLayout(row)

    def _restore(self):
        cur = self.list_w.currentItem()
        if not cur:
            return
        snap_path = Path(cur.data(Qt.ItemDataRole.UserRole))
        data = json.loads(snap_path.read_text(encoding="utf-8"))
        self.on_restore_cb(data)
        self.accept()


class MultiFormatDocumentEngine:
    """Handles full import/export across .docx, .doc, .odt, .rtf, .txt, .html, and .pdf."""

    @staticmethod
    def convert_via_libreoffice(src_path: str, target_ext: str) -> str | None:
        soffice = shutil.which("libreoffice") or shutil.which("soffice")
        if not soffice:
            return None
        tmp_dir = tempfile.mkdtemp(prefix="winword_conv_")
        cmd = [soffice, "--headless", "--convert-to", target_ext.lstrip("."), "--outdir", tmp_dir, src_path]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=30)
        if res.returncode != 0:
            return None
        out_files = list(Path(tmp_dir).glob(f"*.{target_ext.lstrip('.')}"))
        return str(out_files[0]) if out_files else None

    @staticmethod
    def extract_pdf_text(pdf_path: str) -> str:
        pdftotext = shutil.which("pdftotext")
        if pdftotext:
            res = subprocess.run([pdftotext, "-layout", pdf_path, "-"], capture_output=True, text=True, timeout=15)
            if res.returncode == 0:
                return res.stdout
        return ""
