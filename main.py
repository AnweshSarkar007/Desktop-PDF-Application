import sys
import os
import html
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
                             QPushButton, QFileDialog, QListWidget, QLabel, QMessageBox,
                             QSplitter, QTextEdit, QStackedWidget, QInputDialog)
from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QPainter, QPixmap
from converter import PdfReader, PYPDF_AVAILABLE, convert_to_pdf, merge_pdfs, slice_pdf


try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False


PDF_FONT_FAMILY = '"Times New Roman", Times, serif'
PREVIEW_TEXT_LIMIT = 8000
SUPPORTED_EXTENSIONS = {".docx", ".xlsx", ".csv", ".jpg", ".jpeg", ".png", ".html", ".pdf"}


def read_docx_preview(file_path: Path) -> str:
    """Extract a lightweight text preview from a DOCX file without extra dependencies."""
    namespace = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(file_path) as docx:
        xml_content = docx.read("word/document.xml")

    root = ET.fromstring(xml_content)
    paragraphs = []
    for paragraph in root.findall(".//w:p", namespace):
        text_parts = [
            node.text
            for node in paragraph.findall(".//w:t", namespace)
            if node.text
        ]
        if text_parts:
            paragraphs.append("".join(text_parts))

    return "\n\n".join(paragraphs)[:PREVIEW_TEXT_LIMIT] or "No previewable text found."


def read_xlsx_preview(file_path: Path) -> str:
    """Extract worksheet names and shared text from an XLSX file without extra dependencies."""
    namespace = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }

    with zipfile.ZipFile(file_path) as xlsx:
        workbook = ET.fromstring(xlsx.read("xl/workbook.xml"))
        sheets = [
            sheet.attrib.get("name", "Sheet")
            for sheet in workbook.findall(".//main:sheet", namespace)
        ]

        shared_text = []
        if "xl/sharedStrings.xml" in xlsx.namelist():
            strings_root = ET.fromstring(xlsx.read("xl/sharedStrings.xml"))
            for item in strings_root.findall(".//main:si", namespace):
                values = [
                    node.text
                    for node in item.findall(".//main:t", namespace)
                    if node.text
                ]
                if values:
                    shared_text.append("".join(values))

    preview_lines = []
    if sheets:
        preview_lines.append("Sheets: " + ", ".join(sheets))
    if shared_text:
        preview_lines.append("\nPreview text:\n" + "\n".join(shared_text[:80]))

    return "\n".join(preview_lines)[:PREVIEW_TEXT_LIMIT] or "No previewable spreadsheet text found."


def build_text_preview(file_path: Path) -> tuple:
    """Return (content, is_html) for preview rendering."""
    extension = file_path.suffix.lower()

    if extension == ".html":
        return file_path.read_text(encoding="utf-8", errors="replace")[:PREVIEW_TEXT_LIMIT], True
    if extension == ".csv":
        if PANDAS_AVAILABLE:
            df = pd.read_csv(file_path, nrows=50)
            return df.to_html(index=False), True
        return file_path.read_text(encoding="utf-8", errors="replace")[:PREVIEW_TEXT_LIMIT], False
    if extension == ".docx":
        return read_docx_preview(file_path), False
    if extension == ".xlsx":
        return read_xlsx_preview(file_path), False

    return f"Preview is not available for {extension} files.", False


class DropFileListWidget(QListWidget):
    filesDropped = pyqtSignal(list)
    addRequested = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setToolTip("Drop supported files here.")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        files = [
            url.toLocalFile()
            for url in event.mimeData().urls()
            if url.isLocalFile()
        ]
        if files:
            self.filesDropped.emit(files)
            event.acceptProposedAction()
        else:
            event.ignore()

    def mousePressEvent(self, event):
        if self.count() == 0 and event.button() == Qt.MouseButton.LeftButton:
            self.addRequested.emit()
            return
        super().mousePressEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        if self.count() > 0:
            return

        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(QColor(43, 91, 132, 70))

        font = QFont()
        font.setPointSize(64)
        font.setBold(True)
        painter.setFont(font)
        painter.drawText(self.viewport().rect(), Qt.AlignmentFlag.AlignCenter, "+")
        painter.end()


class PDFConverterApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Universal PDF Converter")
        self.setGeometry(100, 100, 900, 520)
        self.selected_files = []

        # Setup UI
        layout = QVBoxLayout()
        
        self.label = QLabel("Select files (DOCX, XLSX, CSV, JPEG, HTML, PNG, PDF):")
        layout.addWidget(self.label)

        self.status_label = QLabel("Ready")
        self.status_label.setWordWrap(True)
        layout.addWidget(self.status_label)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        self.file_list = DropFileListWidget()
        self.file_list.currentRowChanged.connect(self.preview_selected_file)
        self.file_list.filesDropped.connect(self.add_selected_files)
        self.file_list.addRequested.connect(self.add_files)
        splitter.addWidget(self.file_list)

        self.preview_stack = QStackedWidget()

        self.text_preview = QTextEdit()
        self.text_preview.setReadOnly(True)
        self.text_preview.setPlaceholderText("Select a file to preview it here.")
        self.preview_stack.addWidget(self.text_preview)

        self.image_preview = QLabel("Select an image to preview it here.")
        self.image_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.image_preview.setWordWrap(True)
        self.preview_stack.addWidget(self.image_preview)

        splitter.addWidget(self.preview_stack)
        splitter.setSizes([280, 580])
        layout.addWidget(splitter)

        self.btn_remove = QPushButton("Remove Selected File")
        self.btn_remove.clicked.connect(lambda _checked=False: self.remove_selected_file())
        layout.addWidget(self.btn_remove)

        self.btn_convert = QPushButton("Convert to PDF")
        self.btn_convert.clicked.connect(lambda _checked=False: self.process_conversion())
        self.btn_convert.setStyleSheet("background-color: #2b5b84; color: white; font-weight: bold;")
        layout.addWidget(self.btn_convert)

        self.btn_merge = QPushButton("Merge Selected PDFs")
        self.btn_merge.clicked.connect(lambda _checked=False: self.process_merge())
        layout.addWidget(self.btn_merge)

        self.btn_slice = QPushButton("Slice Selected PDF")
        self.btn_slice.clicked.connect(lambda _checked=False: self.process_slice())
        layout.addWidget(self.btn_slice)

        container = QWidget()
        container.setLayout(layout)
        self.setCentralWidget(container)

    def add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, 
            "Select Files to Convert", 
            "", 
            "Supported Files (*.docx *.xlsx *.csv *.jpg *.jpeg *.png *.html *.pdf)"
        )
        self.add_selected_files(files)

    def add_selected_files(self, files):
        if not files:
            return

        skipped_files = []
        added_count = 0
        for file in files:
            file_path = Path(file)
            if file_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
                skipped_files.append(file_path.name)
                continue
            if str(file_path) not in self.selected_files:
                self.selected_files.append(str(file_path))
                self.file_list.addItem(file_path.name)
                added_count += 1

        if self.file_list.currentRow() == -1 and self.selected_files:
            self.file_list.setCurrentRow(0)

        if added_count:
            self.status_label.setText(f"Added {added_count} file(s).")
        if skipped_files:
            QMessageBox.warning(
                self,
                "Unsupported Files",
                "These files were skipped:\n" + "\n".join(skipped_files)
            )

    def remove_selected_file(self):
        selected_row = self.file_list.currentRow()
        if selected_row < 0 or selected_row >= len(self.selected_files):
            QMessageBox.warning(self, "No Selection", "Please select a file to remove.")
            return

        removed_file = self.selected_files.pop(selected_row)
        self.file_list.takeItem(selected_row)
        self.status_label.setText(f"Removed {os.path.basename(removed_file)} from the list.")

        if self.selected_files:
            next_row = min(selected_row, len(self.selected_files) - 1)
            self.file_list.setCurrentRow(next_row)
        else:
            self.preview_selected_file(-1)

    def preview_selected_file(self, row):
        if row < 0 or row >= len(self.selected_files):
            self.preview_stack.setCurrentWidget(self.text_preview)
            self.text_preview.clear()
            self.text_preview.setPlaceholderText("Select a file to preview it here.")
            return

        file_path = Path(self.selected_files[row])
        if not file_path.exists():
            self.preview_stack.setCurrentWidget(self.text_preview)
            self.text_preview.setPlainText(f"File not found:\n{file_path}")
            return

        extension = file_path.suffix.lower()
        if extension in [".jpg", ".jpeg", ".png"]:
            pixmap = QPixmap(str(file_path))
            if pixmap.isNull():
                self.preview_stack.setCurrentWidget(self.text_preview)
                self.text_preview.setPlainText(f"Could not load image preview:\n{file_path}")
                return

            scaled_pixmap = pixmap.scaled(
                560,
                360,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation
            )
            self.image_preview.setPixmap(scaled_pixmap)
            self.preview_stack.setCurrentWidget(self.image_preview)
            return

        self.preview_stack.setCurrentWidget(self.text_preview)
        try:
            content, is_html = build_text_preview(file_path)
            if is_html:
                self.text_preview.setHtml(
                    f"""
                    <html>
                    <head>
                        <style>
                            * {{ font-family: {PDF_FONT_FAMILY}; font-size: 12pt; }}
                            table {{ border-collapse: collapse; width: 100%; }}
                            th, td {{ border: 1px solid #bbb; padding: 4px; }}
                            th {{ background-color: #e9eef5; }}
                        </style>
                    </head>
                    <body>{content}</body>
                    </html>
                    """
                )
            else:
                self.text_preview.setPlainText(content)
        except Exception as e:
            safe_name = html.escape(file_path.name)
            self.text_preview.setHtml(f"<b>Could not preview {safe_name}</b><br>{html.escape(str(e))}")

    def process_conversion(self):
        if not self.selected_files:
            QMessageBox.warning(self, "No Files", "Please add files to convert.")
            return

        # Ask user where to save the PDFs
        output_dir = QFileDialog.getExistingDirectory(self, "Select Output Directory")
        if not output_dir:
            return

        self.btn_convert.setEnabled(False)
        self.status_label.setText("Starting conversion...")
        QApplication.processEvents()

        success_count = 0
        failures = []
        try:
            for file_path in self.selected_files:
                file_name = os.path.basename(file_path)
                self.status_label.setText(f"Converting {file_name}...")
                QApplication.processEvents()

                success, msg = convert_to_pdf(file_path, output_dir)
                if success:
                    success_count += 1
                else:
                    failures.append(f"{file_name}: {msg}")
        finally:
            self.btn_convert.setEnabled(True)

        if success_count > 0:
            self.status_label.setText(f"Complete. Converted {success_count} file(s).")
            if not failures:
                self.selected_files.clear()
                self.file_list.clear()
                self.preview_selected_file(-1)
        else:
            self.status_label.setText("No files were converted.")

        if failures:
            failure_text = "\n\n".join(failures)
            QMessageBox.critical(
                self,
                "Conversion Failed",
                f"Converted {success_count} file(s).\n\nFailed file(s):\n{failure_text}"
            )
        else:
            QMessageBox.information(self, "Complete", f"Successfully converted {success_count} file(s)!")

    def selected_pdf_files(self):
        return [
            file_path
            for file_path in self.selected_files
            if Path(file_path).suffix.lower() == ".pdf"
        ]

    def process_merge(self):
        pdf_files = self.selected_pdf_files()
        if len(pdf_files) < 2:
            QMessageBox.warning(self, "Select PDFs", "Please add at least two PDF files to merge.")
            return

        output_path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Merged PDF",
            "merged.pdf",
            "PDF Files (*.pdf)"
        )
        if not output_path:
            return
        if not output_path.lower().endswith(".pdf"):
            output_path += ".pdf"

        self.status_label.setText("Merging PDFs...")
        QApplication.processEvents()

        success, msg = merge_pdfs(pdf_files, output_path)
        if success:
            self.status_label.setText("Merge complete.")
            QMessageBox.information(self, "Merge Complete", msg)
        else:
            self.status_label.setText("Merge failed.")
            QMessageBox.critical(self, "Merge Failed", msg)

    def process_slice(self):
        selected_row = self.file_list.currentRow()
        if selected_row < 0 or selected_row >= len(self.selected_files):
            QMessageBox.warning(self, "Select PDF", "Please select one PDF file from the list.")
            return

        input_pdf = self.selected_files[selected_row]
        if Path(input_pdf).suffix.lower() != ".pdf":
            QMessageBox.warning(self, "Select PDF", "Slicing only works with a selected PDF file.")
            return
        if not PYPDF_AVAILABLE:
            QMessageBox.critical(self, "Missing Dependency", "pypdf is not installed in the Python environment running this app.")
            return

        try:
            page_count = len(PdfReader(input_pdf).pages)
        except Exception as e:
            QMessageBox.critical(self, "PDF Error", f"Could not read the selected PDF:\n{e}")
            return

        page_ranges, ok = QInputDialog.getText(
            self,
            "Slice PDF",
            f"Enter pages to keep from 1-{page_count}, for example: 1-3,5"
        )
        if not ok or not page_ranges.strip():
            return

        default_name = f"{Path(input_pdf).stem}_slice.pdf"
        output_path, _ = QFileDialog.getSaveFileName(
            self,
            "Save Sliced PDF",
            default_name,
            "PDF Files (*.pdf)"
        )
        if not output_path:
            return
        if not output_path.lower().endswith(".pdf"):
            output_path += ".pdf"

        self.status_label.setText("Slicing PDF...")
        QApplication.processEvents()

        success, msg = slice_pdf(input_pdf, output_path, page_ranges)
        if success:
            self.status_label.setText("Slice complete.")
            QMessageBox.information(self, "Slice Complete", msg)
        else:
            self.status_label.setText("Slice failed.")
            QMessageBox.critical(self, "Slice Failed", msg)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = PDFConverterApp()
    window.show()
    sys.exit(app.exec())
