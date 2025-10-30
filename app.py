import sys
import pandas as pd
import os
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont, QPainter, QColor, QLinearGradient
from datetime import datetime
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QPushButton, QFileDialog,
    QListWidget, QLabel, QComboBox, QProgressBar, QHBoxLayout,
    QScrollArea, QMessageBox
)


class MergeFilesThread(QThread):
    progress = pyqtSignal(int)
    result = pyqtSignal(str)

    def __init__(self, files, mode, output_filename):
        super().__init__()
        self.files = files
        self.mode = mode
        self.output_filename = output_filename

    def run(self):
        try:
            df_list = []
            for i, file in enumerate(self.files):
                df_list.append(pd.read_excel(file))
                self.progress.emit(int((i + 1) / len(self.files) * 100))

            download_path = os.path.join(os.path.expanduser("~"), "Downloads")
            output_file = os.path.join(download_path, self.output_filename)
            if self.mode == "Workbook":
                merged_df = pd.concat(df_list, ignore_index=True)
                merged_df.to_excel(output_file, index=False)
            elif self.mode == "Worksheet":
                with pd.ExcelWriter(output_file) as writer:
                    for i, df in enumerate(df_list):
                        df.to_excel(writer, sheet_name=f"Sheet{i+1}", index=False)

            self.result.emit(f"✅ Merged successfully! Saved to:\n{output_file}")
        except Exception as e:
            self.result.emit(f"❌ Error merging files:\n{e}")


class MultiFileOpener(QWidget):
    def __init__(self, mode):
        super().__init__()
        self.mode = mode
        self.file_paths = []
        self.initUI()

    def initUI(self):
        layout = QVBoxLayout()
        layout.setSpacing(15)
        layout.setContentsMargins(40, 40, 40, 40)

        # --- Title ---
        self.Label = QLabel("Excel File Merger", self)
        font = QFont("Segoe UI", 30, QFont.Bold)
        self.Label.setFont(font)
        self.Label.setAlignment(Qt.AlignCenter)
        self.Label.setStyleSheet("color: white; margin-bottom: 20px;")
        layout.addWidget(self.Label)

        # --- File list ---
        self.listWidget = QListWidget(self)
        self.listWidget.setStyleSheet("""
            QListWidget {
                background-color: white;
                border-radius: 10px;
                padding: 10px;
                font-size: 12px;
            }
            QListWidget::item:selected {
                background-color: #87CEFA;
                color: black;
            }
        """)
        layout.addWidget(self.listWidget)

        # --- File control buttons ---
        btn_style = """
            QPushButton {
                background-color: #f2f2f2;
                border-radius: 6px;
                padding: 8px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #dcdcdc;
            }
            QPushButton:pressed {
                background-color: #bfbfbf;
            }
        """

        button_layout = QHBoxLayout()
        self.moveUpButton = QPushButton("⬆ Move Up")
        self.moveDownButton = QPushButton("⬇ Move Down")
        self.deleteButton = QPushButton("🗑 Delete")
        for b in [self.moveUpButton, self.moveDownButton, self.deleteButton]:
            b.setStyleSheet(btn_style)
        button_layout.addWidget(self.moveUpButton)
        button_layout.addWidget(self.moveDownButton)
        button_layout.addWidget(self.deleteButton)
        layout.addLayout(button_layout)

        self.moveUpButton.clicked.connect(self.moveUp)
        self.moveDownButton.clicked.connect(self.moveDown)
        self.deleteButton.clicked.connect(self.deleteItem)

        # --- Select files ---
        self.button = QPushButton("📂 Select Files", self)
        self.button.setStyleSheet("""
            QPushButton {
                background-color: #00B894;
                color: white;
                font-weight: bold;
                border-radius: 8px;
                padding: 10px;
            }
            QPushButton:hover { background-color: #019874; }
        """)
        self.button.clicked.connect(self.openFiles)
        layout.addWidget(self.button)

        # --- Merge mode selection ---
        saveus_layout = QHBoxLayout()
        self.fix_window_button = QPushButton("🧩 Merge Into")
        self.fix_window_button.setStyleSheet(btn_style)
        self.fix_window_button.clicked.connect(self.fix_window)

        self.selection_combo = QComboBox()
        self.selection_combo.addItems([" ", "Workbook", "Worksheet"])
        self.selection_combo.setStyleSheet("""
            QComboBox {
                background-color: #ffffff;
                border-radius: 6px;
                padding: 6px;
                font-size: 12px;
            }
        """)
        saveus_layout.addWidget(self.fix_window_button)
        saveus_layout.addWidget(self.selection_combo)
        layout.addLayout(saveus_layout)

        # --- Merge + progress bar ---
        Merger_layout = QHBoxLayout()
        self.window_button = QPushButton("🚀 Merge", self)
        self.window_button.setStyleSheet("""
            QPushButton {
                background-color: #0984e3;
                color: white;
                font-weight: bold;
                border-radius: 8px;
                padding: 10px;
            }
            QPushButton:hover { background-color: #0774c3; }
        """)
        self.window_button.clicked.connect(self.mergeFiles)
        Merger_layout.addWidget(self.window_button)

        self.progressBar = QProgressBar(self)
        self.progressBar.setAlignment(Qt.AlignCenter)
        self.progressBar.setStyleSheet("""
            QProgressBar {
                border-radius: 10px;
                text-align: center;
                background-color: #f0f0f0;
                height: 20px;
            }
            QProgressBar::chunk {
                background-color: #6c5ce7;
                border-radius: 10px;
            }
        """)
        Merger_layout.addWidget(self.progressBar)
        layout.addLayout(Merger_layout)

        # --- Status message ---
        self.statusLabel = QLabel(" ", self)
        self.statusLabel.setAlignment(Qt.AlignCenter)
        self.statusLabel.setStyleSheet("color: white; font-size: 13px; margin-top: 10px;")
        layout.addWidget(self.statusLabel)

        self.setLayout(layout)

    # ========== FUNCTIONS ==========
    def paintEvent(self, event):
        painter = QPainter(self)
        gradient = QLinearGradient(0, 0, self.width(), self.height())
        gradient.setColorAt(0.0, QColor(72, 61, 139))
        gradient.setColorAt(1.0, QColor(0, 191, 99))
        painter.fillRect(self.rect(), gradient)

    def openFiles(self):
        files, _ = QFileDialog.getOpenFileNames(self, "Select Excel Files", "", "Excel Files (*.xlsx *.xls)")
        if files:
            self.file_paths = files
            self.listWidget.clear()
            self.listWidget.addItems([os.path.basename(f) for f in files])
            self.statusLabel.setText(f"{len(files)} files selected.")

    def fix_window(self):
        self.mode = self.selection_combo.currentText()

    def moveUp(self):
        row = self.listWidget.currentRow()
        if row > 0:
            item = self.listWidget.takeItem(row)
            self.listWidget.insertItem(row - 1, item)
            self.listWidget.setCurrentRow(row - 1)
            self.file_paths.insert(row - 1, self.file_paths.pop(row))

    def moveDown(self):
        row = self.listWidget.currentRow()
        if row < self.listWidget.count() - 1:
            item = self.listWidget.takeItem(row)
            self.listWidget.insertItem(row + 1, item)
            self.listWidget.setCurrentRow(row + 1)
            self.file_paths.insert(row + 1, self.file_paths.pop(row))

    def deleteItem(self):
        row = self.listWidget.currentRow()
        if row >= 0:
            self.listWidget.takeItem(row)
            del self.file_paths[row]

    def mergeFiles(self):
        self.fix_window()
        if not self.file_paths:
            QMessageBox.warning(self, "No Files", "Please select at least one file.")
            return

        if self.mode.strip() == "":
            QMessageBox.warning(self, "No Mode Selected", "Please select merge mode: Workbook or Worksheet.")
            return

        output_filename = self.generate_output_filename()
        self.merge_thread = MergeFilesThread(self.file_paths, self.mode, output_filename)
        self.merge_thread.progress.connect(self.progressBar.setValue)
        self.merge_thread.result.connect(self.showResult)
        self.merge_thread.start()

    def generate_output_filename(self):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        base_names = [os.path.splitext(os.path.basename(p))[0] for p in self.file_paths]
        joined = "_".join(base_names)[:80]
        return f"{joined}_{timestamp}.xlsx"

    def showResult(self, message):
        if "✅" in message:
            self.statusLabel.setStyleSheet("color: #00ff99; font-weight: bold;")
        else:
            self.statusLabel.setStyleSheet("color: #ff6b6b; font-weight: bold;")
        self.statusLabel.setText(message)


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        scroll_area = QScrollArea()
        scroll_area.setWidgetResizable(True)

        main_widget = QWidget()
        self.multi_file_opener = MultiFileOpener("")

        scroll_layout = QVBoxLayout(main_widget)
        scroll_layout.addWidget(self.multi_file_opener)
        scroll_area.setWidget(main_widget)

        layout = QVBoxLayout()
        layout.addWidget(scroll_area)

        self.setWindowTitle("Excel File Merger")
        self.resize(600, 700)
        self.setLayout(layout)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())
