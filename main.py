import sys
import os
import pandas as pd
from datetime import datetime
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QColor, QLinearGradient, QPainter
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLabel, QListWidget, QPushButton,
    QComboBox, QFileDialog, QVBoxLayout, QHBoxLayout, QProgressBar, QFrame, QMessageBox
)

class MergeThread(QThread):
    progress = pyqtSignal(int)
    result = pyqtSignal(str)

    def __init__(self, files, mode, output_filename):
        super().__init__()
        self.files = files
        self.mode = mode
        self.output_filename = output_filename

    def run(self):
        try:
            dfs = []
            for i, file in enumerate(self.files):
                dfs.append(pd.read_excel(file))
                self.progress.emit(int((i + 1) / len(self.files) * 100))

            download_path = os.path.join(os.path.expanduser("~"), "Downloads")
            output_path = os.path.join(download_path, self.output_filename)

            if self.mode == "Workbook":
                merged = pd.concat(dfs, ignore_index=True)
                merged.to_excel(output_path, index=False)
            elif self.mode == "Worksheet":
                with pd.ExcelWriter(output_path) as writer:
                    for i, df in enumerate(dfs):
                        df.to_excel(writer, sheet_name=f"Sheet{i+1}", index=False)

            self.result.emit(f"✅ Merged file saved to: {output_path}")
        except Exception as e:
            self.result.emit(f"❌ Error: {e}")

class ExcelMerger(QMainWindow):
    def __init__(self):
        super().__init__()
        self.files = []
        self.mode = ""
        self.initUI()

    def paintEvent(self, event):
        painter = QPainter(self)
        gradient = QLinearGradient(0, 0, self.width(), self.height())
        gradient.setColorAt(0, QColor(58, 123, 213))
        gradient.setColorAt(1, QColor(0, 210, 255))
        painter.fillRect(self.rect(), gradient)

    def initUI(self):
        self.setWindowTitle("Excel File Merger")
        self.setGeometry(400, 100, 1000, 700)

        font_title = QFont("Segoe UI", 20, QFont.Bold)
        font_normal = QFont("Segoe UI", 10)

        # ===== Main Container =====
        container = QWidget()
        layout = QVBoxLayout(container)
        layout.setSpacing(20)

        # ===== Title =====
        title = QLabel("Excel File Merger")
        title.setAlignment(Qt.AlignCenter)
        title.setFont(font_title)
        title.setStyleSheet("color: white;")

        # ===== List Widget =====
        self.file_list = QListWidget()
        self.file_list.setStyleSheet("""
            QListWidget {
                background-color: #ffffff;
                border-radius: 10px;
                padding: 10px;
            }
        """)

        # ===== Button Row 1 =====
        row1 = QHBoxLayout()
        self.select_btn = QPushButton("Select Files")
        self.move_up = QPushButton("Move Up")
        self.move_down = QPushButton("↓ Move Down")
        self.delete_btn = QPushButton("Delete")
        for btn in [self.select_btn, self.move_up, self.move_down, self.delete_btn]:
            btn.setFont(font_normal)
            btn.setStyleSheet("""
                QPushButton {
                    background-color: #f2f2f2;
                    border-radius: 6px;
                    padding: 8px;
                }
                QPushButton:hover {
                    background-color: #d9d9d9;
                }
            """)
            row1.addWidget(btn)

        # ===== Merge Options =====
        row2 = QHBoxLayout()
        self.mode_box = QComboBox()
        self.mode_box.addItems(["Select Mode", "Workbook", "Worksheet"])
        self.merge_btn = QPushButton("Merge Files")
        self.merge_btn.setFont(font_normal)
        self.merge_btn.setStyleSheet("""
            QPushButton {
                background-color: #ffffff;
                color: white;
                border-radius: 6px;
                padding: 10px;
            }
            QPushButton:hover {
                background-color: #0f0f0f;
            }
        """)
        row2.addWidget(self.mode_box)
        row2.addWidget(self.merge_btn)

        # ===== Progress Bar =====
        self.progress = QProgressBar()
        self.progress.setValue(0)
        self.progress.setStyleSheet("""
            QProgressBar {
                background-color: #e0e0e0;
                border-radius: 8px;
                text-align: center;
            }
            QProgressBar::chunk {
                background-color: #27ae60;
                border-radius: 8px;
            }
        """)

        # ===== Status Label =====
        self.status = QLabel("")
        self.status.setAlignment(Qt.AlignCenter)
        self.status.setFont(font_normal)
        self.status.setStyleSheet("color: white;")

        # Add to layout
        layout.addWidget(title)
        layout.addWidget(self.file_list)
        layout.addLayout(row1)
        layout.addLayout(row2)
        layout.addWidget(self.progress)
        layout.addWidget(self.status)

        self.setCentralWidget(container)

        # ===== Button Actions =====
        self.select_btn.clicked.connect(self.select_files)
        self.move_up.clicked.connect(self.moveUp)
        self.move_down.clicked.connect(self.moveDown)
        self.delete_btn.clicked.connect(self.deleteItem)
        self.merge_btn.clicked.connect(self.start_merge)

    # ========== FUNCTIONALITY ==========
    def select_files(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Select Excel Files", "", "Excel Files (*.xlsx *.xls)")
        if files:
            self.files = files
            self.file_list.clear()
            self.file_list.addItems([os.path.basename(f) for f in files])
            self.status.setText(f"{len(files)} files selected.")

    def moveUp(self):
        row = self.file_list.currentRow()
        if row > 0:
            item = self.file_list.takeItem(row)
            self.file_list.insertItem(row - 1, item)
            self.file_list.setCurrentRow(row - 1)
            self.files.insert(row - 1, self.files.pop(row))

    def moveDown(self):
        row = self.file_list.currentRow()
        if row < self.file_list.count() - 1:
            item = self.file_list.takeItem(row)
            self.file_list.insertItem(row + 1, item)
            self.file_list.setCurrentRow(row + 1)
            self.files.insert(row + 1, self.files.pop(row))

    def deleteItem(self):
        row = self.file_list.currentRow()
        if row >= 0:
            self.file_list.takeItem(row)
            del self.files[row]

    def start_merge(self):
        mode = self.mode_box.currentText()
        if not self.files:
            QMessageBox.warning(self, "Warning", "Please select at least one Excel file.")
            return
        if mode == "Select Mode":
            QMessageBox.warning(self, "Warning", "Please choose merge mode.")
            return

        filename = "_".join([os.path.splitext(os.path.basename(f))[0] for f in self.files])
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        filename = f"{filename[:60]}_{timestamp}.xlsx"

        self.thread = MergeThread(self.files, mode, filename)
        self.thread.progress.connect(self.progress.setValue)
        self.thread.result.connect(self.show_status)
        self.thread.start()

    def show_status(self, message):
        self.status.setText(message)
        if "✅" in message:
            self.status.setStyleSheet("color: #00ff99;")
        else:
            self.status.setStyleSheet("color: #ff4d4d;")

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ExcelMerger()
    window.show()
    sys.exit(app.exec_())
