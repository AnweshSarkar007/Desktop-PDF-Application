# Desktop PDF Application

A PyQt6 desktop application for converting common document formats to PDF and managing PDF files with merge and slice tools.

## Features

- Convert files to PDF:
  - DOCX
  - XLSX
  - CSV
  - JPG/JPEG
  - PNG
  - HTML
- Preview uploaded files before processing.
- Add files by clicking the empty file-list area or dragging files into it.
- Remove selected files from the upload list without deleting them from disk.
- Merge multiple selected PDF files into one PDF.
- Slice a selected PDF using page ranges such as `1-3,5,8-10`.
- Generated HTML/CSV PDFs use Times New Roman styling.

## Project Structure

```text
.
|-- main.py            # PyQt6 desktop UI
|-- converter.py       # Conversion, merge, and slice backend logic
|-- requirements.txt   # Python dependencies
`-- .gitignore
```

## Setup

Create and activate a virtual environment, then install dependencies:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Run the application:

```bash
python main.py
```

## External Requirements

Some conversions need external software in addition to Python packages:

- DOCX/XLSX conversion requires LibreOffice installed and available as `soffice`, or installed in one of the standard Windows LibreOffice paths.
- HTML/CSV conversion uses `pdfkit`, which requires `wkhtmltopdf` installed on the system.
- PDF merge and slice require the Python package `pypdf`.

Image conversion uses Pillow and does not need external software.

## Usage

1. Open the app with `python main.py`.
2. Add files by clicking the empty upload area or dragging supported files into the file list.
3. Select a file to preview it.
4. Use **Convert to PDF** to convert uploaded files.
5. Use **Merge Selected PDFs** after adding at least two PDF files.
6. Use **Slice Selected PDF** after selecting one PDF, then enter page ranges like `1-3,5`.

## Notes and Trade-offs

- DOCX/XLSX output depends on LibreOffice rendering, so fonts and layout are mostly controlled by the source document.
- JPG/PNG files are image-based, so there is no editable document font to change.
- PDF preview is currently lightweight; the app focuses on conversion and PDF operations rather than full PDF rendering.
- The backend functions in `converter.py` are separated from the UI so conversion, merge, and slice logic can be tested or reused independently.
