import subprocess
from pathlib import Path

try:
    import pdfkit
    PDFKIT_AVAILABLE = True
except ImportError:
    PDFKIT_AVAILABLE = False

try:
    from PIL import Image
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

try:
    from pypdf import PdfReader, PdfWriter
    PYPDF_AVAILABLE = True
except ImportError:
    PdfReader = None
    PdfWriter = None
    PYPDF_AVAILABLE = False


PDF_FONT_FAMILY = '"Times New Roman", Times, serif'


def convert_to_pdf(file_path: str, output_dir: str) -> tuple:
    """Convert a supported source file to PDF. Returns (success, message)."""
    file_path = Path(file_path)
    output_dir = Path(output_dir)
    output_path = output_dir / f"{file_path.stem}.pdf"
    extension = file_path.suffix.lower()

    try:
        if not file_path.exists():
            return False, f"File not found: {file_path}"

        output_dir.mkdir(parents=True, exist_ok=True)

        if extension == ".html":
            return convert_html_to_pdf(file_path, output_path)
        if extension in [".jpg", ".jpeg", ".png"]:
            return convert_image_to_pdf(file_path, output_path)
        if extension == ".csv":
            return convert_csv_to_pdf(file_path, output_path)
        if extension in [".docx", ".xlsx"]:
            return convert_libreoffice(file_path, output_path)

        return False, f"Unsupported file type: {extension}"
    except Exception as e:
        return False, str(e)


def convert_html_to_pdf(input_path: Path, output_path: Path) -> tuple:
    if not PDFKIT_AVAILABLE:
        return False, "pdfkit is not installed"

    font_css = output_path.parent / f"{input_path.stem}_pdf_font.css"
    font_css.write_text(
        f"* {{ font-family: {PDF_FONT_FAMILY} !important; }}",
        encoding="utf-8"
    )

    try:
        pdfkit.from_file(
            str(input_path),
            str(output_path),
            options={"user-style-sheet": str(font_css)}
        )
        return True, "Converted using pdfkit"
    finally:
        if font_css.exists():
            font_css.unlink()


def convert_image_to_pdf(input_path: Path, output_path: Path) -> tuple:
    if not PIL_AVAILABLE:
        return False, "Pillow is not installed"

    img = Image.open(input_path)
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img.save(output_path, "PDF", resolution=100.0)
    return True, "Converted image to PDF"


def convert_csv_to_pdf(input_path: Path, output_path: Path) -> tuple:
    if not PANDAS_AVAILABLE:
        return False, "pandas is not installed"
    if not PDFKIT_AVAILABLE:
        return False, "pdfkit is not installed"

    df = pd.read_csv(input_path)
    html_table = df.to_html(index=False)
    html_content = f"""
    <html>
    <head>
        <style>
            * {{ font-family: {PDF_FONT_FAMILY} !important; }}
            table {{ border-collapse: collapse; width: 100%; }}
            th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
            th {{ background-color: #2b5b84; color: white; }}
            tr:nth-child(even) {{ background-color: #f2f2f2; }}
        </style>
    </head>
    <body>
        <h1>{input_path.stem}</h1>
        {html_table}
    </body>
    </html>
    """

    temp_html = input_path.parent / f"{input_path.stem}_temp.html"
    temp_html.write_text(html_content, encoding="utf-8")

    try:
        pdfkit.from_file(str(temp_html), str(output_path))
        return True, "Converted CSV to PDF"
    finally:
        if temp_html.exists():
            temp_html.unlink()


def convert_libreoffice(input_path: Path, output_path: Path) -> tuple:
    output_dir = str(output_path.parent)
    libreoffice_paths = [
        "soffice",
        "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
        "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    ]

    for lo_path in libreoffice_paths:
        try:
            result = subprocess.run(
                [lo_path, "--headless", "--convert-to", "pdf", "--outdir", output_dir, str(input_path)],
                capture_output=True,
                text=True,
                timeout=60
            )
            if result.returncode == 0:
                temp_pdf = Path(output_dir) / f"{input_path.stem}.pdf"
                if temp_pdf.exists() and temp_pdf != output_path:
                    temp_pdf.rename(output_path)
                if output_path.exists():
                    return True, "Converted using LibreOffice"
                details = result.stderr.strip() or result.stdout.strip() or "LibreOffice did not create a PDF."
                return False, details
        except FileNotFoundError:
            continue
        except Exception as e:
            return False, str(e)

    return False, "LibreOffice not found. Please install LibreOffice."


def merge_pdfs(pdf_paths: list, output_path: str) -> tuple:
    """Merge PDF files in the supplied order. Returns (success, message)."""
    if not PYPDF_AVAILABLE:
        return False, "pypdf is not installed"

    if len(pdf_paths) < 2:
        return False, "Please select at least two PDF files to merge."

    writer = PdfWriter()
    try:
        for pdf_path in pdf_paths:
            path = Path(pdf_path)
            if path.suffix.lower() != ".pdf":
                return False, f"Merge only supports PDF files: {path.name}"
            if not path.exists():
                return False, f"File not found: {path}"

            reader = PdfReader(str(path))
            for page in reader.pages:
                writer.add_page(page)

        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with output_path.open("wb") as output_file:
            writer.write(output_file)
        return True, f"Merged {len(pdf_paths)} PDF file(s)."
    except Exception as e:
        return False, str(e)


def slice_pdf(input_pdf: str, output_path: str, page_ranges: str) -> tuple:
    """Create a new PDF from 1-based page ranges like '1-3,5,8-10'."""
    if not PYPDF_AVAILABLE:
        return False, "pypdf is not installed"

    input_pdf = Path(input_pdf)
    output_path = Path(output_path)
    if input_pdf.suffix.lower() != ".pdf":
        return False, "Slice only supports PDF files."
    if not input_pdf.exists():
        return False, f"File not found: {input_pdf}"
    if input_pdf.resolve() == output_path.resolve():
        return False, "Choose a different output file. The sliced PDF cannot overwrite the original file."

    try:
        reader = PdfReader(str(input_pdf))
        if reader.is_encrypted:
            return False, "This PDF is encrypted. Please unlock it before slicing."

        page_indexes = parse_page_ranges(page_ranges, len(reader.pages))

        writer = PdfWriter()
        for page_index in page_indexes:
            writer.add_page(reader.pages[page_index])

        output_path.parent.mkdir(parents=True, exist_ok=True)
        with output_path.open("wb") as output_file:
            writer.write(output_file)
        return True, f"Created PDF with {len(page_indexes)} page(s)."
    except ValueError as e:
        return False, str(e)
    except Exception as e:
        return False, f"Could not slice PDF: {e}"


def parse_page_ranges(page_ranges: str, page_count: int) -> list:
    indexes = []
    cleaned = page_ranges.replace(" ", "")
    if not cleaned:
        raise ValueError("Please enter pages, for example: 1-3,5")
    if page_count < 1:
        raise ValueError("This PDF has no pages.")

    for part in cleaned.split(","):
        if not part:
            continue
        if "-" in part:
            start_text, end_text = part.split("-", 1)
            if not start_text.isdigit() or not end_text.isdigit():
                raise ValueError(f"Invalid page range: {part}. Use numbers like 1-3,5.")
            start = int(start_text)
            end = int(end_text)
            if start > end:
                raise ValueError(f"Invalid page range: {part}")
            page_numbers = range(start, end + 1)
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number: {part}. Use numbers like 1-3,5.")
            page_numbers = [int(part)]

        for page_number in page_numbers:
            if page_number < 1 or page_number > page_count:
                raise ValueError(f"Page {page_number} is outside 1-{page_count}")
            page_index = page_number - 1
            if page_index not in indexes:
                indexes.append(page_index)

    if not indexes:
        raise ValueError("No valid pages selected.")

    return indexes
