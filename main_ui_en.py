import os
import sys
from pathlib import Path
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPlainTextEdit, QLineEdit, QPushButton, QFileDialog, QMessageBox
)
from engine import BASE_DIR, run_reconcile


class ReconcilerWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Offline Messy Log Cleaner & Auto Reconciler v0.1")
        self.resize(760, 620)
        self.last_output = None
        self.init_ui()
        self.load_default_sample()

    def init_ui(self):
        layout = QVBoxLayout(self)

        file_row = QHBoxLayout()
        self.ledger_edit = QLineEdit(str(BASE_DIR / "sample_ledger_en.xlsx"))
        browse_btn = QPushButton("Browse Ledger Excel...")
        browse_btn.clicked.connect(self.pick_ledger)
        file_row.addWidget(QLabel("Master Ledger Excel:"))
        file_row.addWidget(self.ledger_edit)
        file_row.addWidget(browse_btn)
        layout.addLayout(file_row)

        top_btn_row = QHBoxLayout()
        top_btn_row.addWidget(QLabel("Raw Messy Logs / Text（Paste directly or import .txt）："))
        import_txt_btn = QPushButton("Import .txt File")
        import_txt_btn.clicked.connect(self.pick_txt)
        top_btn_row.addWidget(import_txt_btn)
        layout.addLayout(top_btn_row)

        self.raw_text_edit = QPlainTextEdit()
        layout.addWidget(self.raw_text_edit)

        act_row = QHBoxLayout()
        self.run_btn = QPushButton("⚡ Clean & Reconcile")
        self.open_btn = QPushButton("📊 Open Result Excel")
        self.open_btn.setEnabled(False)
        self.run_btn.clicked.connect(self.on_run)
        self.open_btn.clicked.connect(self.on_open_excel)
        act_row.addWidget(self.run_btn)
        act_row.addWidget(self.open_btn)
        layout.addLayout(act_row)

        self.status_label = QLabel('Ready: Paste raw logs or click "Clean & Reconcile" to test sample data.')
        layout.addWidget(self.status_label)

    def load_default_sample(self):
        sample_file = BASE_DIR / "sample_raw.txt"
        if sample_file.exists():
            self.raw_text_edit.setPlainText(sample_file.read_text(encoding="utf-8"))

    def pick_ledger(self):
        path, _ = QFileDialog.getOpenFileName(self, "Browse Ledger Excel", str(BASE_DIR), "Excel Files (*.xlsx)")
        if path:
            self.ledger_edit.setText(path)

    def pick_txt(self):
        path, _ = QFileDialog.getOpenFileName(self, "Sample Text", str(BASE_DIR), "Text Files (*.txt);;All Files (*)")
        if path:
            self.raw_text_edit.setPlainText(Path(path).read_text(encoding="utf-8", errors="replace"))

    def on_run(self):
        raw_text = self.raw_text_edit.toPlainText()
        ledger_path = self.ledger_edit.text().strip()
        if not ledger_path or not Path(ledger_path).exists():
            QMessageBox.warning(self, "Notice", "Sample Text Excel File。")
            return

        try:
            out_path, stats = run_reconcile(raw_text, ledger_path)
            self.last_output = out_path
            self.open_btn.setEnabled(True)
            summary = " | ".join(f"{k}: {v}" for k, v in stats.items())
            self.status_label.setText(f"✅ Done -> {out_path}\nSummary：{summary}")
            QMessageBox.information(self, "Reconciliation Complete", f"Report Generated：\n{out_path}\n\n{summary}")
        except Exception as e:
            QMessageBox.critical(self, "Execution Error", str(e))

    def on_open_excel(self):
        if self.last_output and Path(self.last_output).exists():
            os.startfile(self.last_output)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    win = ReconcilerWindow()
    win.show()
    sys.exit(app.exec())
