import csv
import json
import sqlite3
from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QFormLayout, QComboBox, QLineEdit,
    QPushButton, QLabel, QTableWidget, QTableWidgetItem, QFileDialog,
    QMessageBox, QListWidget
)


class CitationManagerDialog(QDialog):
    """Academic Citation & Bibliography engine supporting APA, MLA, Chicago, and IEEE."""

    def __init__(self, sources: list[dict], on_insert_citation, on_insert_bib, parent=None):
        super().__init__(parent)
        self.sources = sources
        self.on_insert_citation = on_insert_citation
        self.on_insert_bib = on_insert_bib
        self.setWindowTitle("Manage Sources & Citations")
        self.resize(520, 390)
        vl = QVBoxLayout(self)

        top = QHBoxLayout()
        top.addWidget(QLabel("Style:"))
        self.style_cb = QComboBox()
        self.style_cb.addItems(["APA 7th", "MLA 9th", "Chicago", "IEEE"])
        top.addWidget(self.style_cb)
        vl.addLayout(top)

        self.list_w = QListWidget()
        self._refresh_list()
        vl.addWidget(self.list_w)

        form = QFormLayout()
        self.author_ed = QLineEdit()
        self.title_ed = QLineEdit()
        self.year_ed = QLineEdit("2026")
        self.pub_ed = QLineEdit()
        form.addRow("Author (Last, First):", self.author_ed)
        form.addRow("Title:", self.title_ed)
        form.addRow("Year:", self.year_ed)
        form.addRow("Publisher / Journal:", self.pub_ed)
        vl.addLayout(form)

        row = QHBoxLayout()
        b_add = QPushButton("Add Source")
        b_add.clicked.connect(self._add_source)
        b_cit = QPushButton("Insert Citation")
        b_cit.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 5px 12px; border: none; border-radius: 3px;")
        b_cit.clicked.connect(self._insert_cit)
        b_bib = QPushButton("Insert Bibliography")
        b_bib.clicked.connect(self._insert_bib)
        row.addWidget(b_add)
        row.addStretch()
        row.addWidget(b_cit)
        row.addWidget(b_bib)
        vl.addLayout(row)

    def _refresh_list(self):
        self.list_w.clear()
        for idx, s in enumerate(self.sources, 1):
            self.list_w.addItem(f"[{idx}] {s['author']} ({s['year']}). {s['title']}. {s['publisher']}")

    def _add_source(self):
        if not self.author_ed.text().strip() or not self.title_ed.text().strip():
            return
        self.sources.append({
            "author": self.author_ed.text().strip(),
            "title": self.title_ed.text().strip(),
            "year": self.year_ed.text().strip() or "n.d.",
            "publisher": self.pub_ed.text().strip(),
        })
        self.author_ed.clear()
        self.title_ed.clear()
        self.pub_ed.clear()
        self._refresh_list()

    def _insert_cit(self):
        idx = self.list_w.currentRow()
        if idx < 0 and self.sources:
            idx = 0
        if idx < 0:
            return
        s = self.sources[idx]
        style = self.style_cb.currentText()
        last = s["author"].split(",")[0].strip()
        if style == "IEEE":
            txt = f"[{idx + 1}]"
        elif style == "MLA 9th":
            txt = f"({last})"
        else:
            txt = f"({last}, {s['year']})"
        self.on_insert_citation(txt)
        self.accept()

    def _insert_bib(self):
        if not self.sources:
            return
        style = self.style_cb.currentText()
        lines = ["References" if style == "APA 7th" else "Bibliography"]
        for idx, s in enumerate(self.sources, 1):
            if style == "IEEE":
                lines.append(f"[{idx}] {s['author']}, \"{s['title']},\" {s['publisher']}, {s['year']}.")
            else:
                lines.append(f"{s['author']} ({s['year']}). {s['title']}. {s['publisher']}.")
        self.on_insert_bib("\n".join(lines))
        self.accept()


class MailMergeEngine:
    """Full Mailings subsystem: CSV/JSON/SQLite recipient loader, field substitution, and batch export."""

    def __init__(self):
        self.records: list[dict[str, str]] = [
            {"FirstName": "Bravin", "LastName": "Kiplagat", "Company": "Primordia Tech Labs", "City": "Nairobi"},
            {"FirstName": "Sarah", "LastName": "Mwangi", "Company": "Kenyatta University", "City": "Kiwanja"},
        ]
        self.current_idx = 0

    def load_file(self, path: str) -> int:
        ext = Path(path).suffix.lower()
        loaded: list[dict[str, str]] = []
        if ext == ".csv":
            with open(path, "r", encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    loaded.append({str(k): str(v or "") for k, v in row.items()})
        elif ext == ".json":
            raw = json.loads(Path(path).read_text(encoding="utf-8"))
            if isinstance(raw, list):
                for row in raw:
                    if isinstance(row, dict):
                        loaded.append({str(k): str(v or "") for k, v in row.items()})
        elif ext in (".sqlite", ".db"):
            con = sqlite3.connect(path)
            cur = con.cursor()
            tables = [r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()]
            if tables:
                cur.execute(f"SELECT * FROM {tables[0]}")
                cols = [d[0] for d in cur.description]
                for row in cur.fetchall():
                    loaded.append({cols[i]: str(row[i] or "") for i in range(len(cols))})
            con.close()
        if loaded:
            self.records = loaded
            self.current_idx = 0
        return len(loaded)

    def fields(self) -> list[str]:
        return list(self.records[0].keys()) if self.records else []

    def render_text(self, template_text: str, idx: int | None = None) -> str:
        if not self.records:
            return template_text
        rec = self.records[max(0, min(len(self.records) - 1, self.current_idx if idx is None else idx))]
        out = template_text
        for k, v in rec.items():
            out = out.replace(f"«{k}»", v)
        return out


class RecipientListDialog(QDialog):
    def __init__(self, engine: MailMergeEngine, parent=None):
        super().__init__(parent)
        self.engine = engine
        self.setWindowTitle("Mail Merge Recipients")
        self.resize(560, 360)
        vl = QVBoxLayout(self)

        self.tbl = QTableWidget()
        self._populate()
        vl.addWidget(self.tbl)

        row = QHBoxLayout()
        b_imp = QPushButton("Import CSV / JSON / SQLite…")
        b_imp.clicked.connect(self._import)
        b_ok = QPushButton("OK")
        b_ok.setStyleSheet("background: #2B579A; color: #FFFFFF; padding: 5px 16px; border: none; border-radius: 3px;")
        b_ok.clicked.connect(self.accept)
        row.addWidget(b_imp)
        row.addStretch()
        row.addWidget(b_ok)
        vl.addLayout(row)

    def _populate(self):
        cols = self.engine.fields()
        self.tbl.setColumnCount(len(cols))
        self.tbl.setHorizontalHeaderLabels(cols)
        self.tbl.setRowCount(len(self.engine.records))
        for r, rec in enumerate(self.engine.records):
            for c, col in enumerate(cols):
                self.tbl.setItem(r, c, QTableWidgetItem(rec.get(col, "")))

    def _import(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Select Data Source", "", "Data Sources (*.csv *.json *.sqlite *.db);;All Files (*)"
        )
        if path:
            n = self.engine.load_file(path)
            self._populate()
            QMessageBox.information(self, "Mail Merge", f"Loaded {n} recipient record(s).")
