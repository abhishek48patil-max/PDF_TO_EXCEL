import io
import re
import os
from collections import defaultdict

import pdfplumber
import fitz
import pytesseract
from PIL import Image

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


app = FastAPI(title="Universal PDF to Excel Engine")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Windows par Tesseract installed ho to zarurat padne par path set karo.
# Example:
# pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"


HEADER_WORDS = {
    "date", "transaction date", "value date", "posting date",
    "description", "particulars", "narration", "details",
    "debit", "credit", "withdrawal", "deposit",
    "balance", "amount", "cheque", "check", "reference",
    "ref no", "transaction id", "type"
}


def clean_cell(value):
    if value is None:
        return ""

    value = str(value)
    value = value.replace("\n", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def clean_row(row):
    return [clean_cell(cell) for cell in row]


def normalize(value):
    value = clean_cell(value).lower()
    value = re.sub(r"[^a-z0-9 ]", "", value)
    return value.strip()


def is_empty_row(row):
    return not any(clean_cell(cell) for cell in row)


def header_score(row):
    """
    Header ko fixed bank format se nahi,
    common banking column names se identify karta hai.
    """
    score = 0

    for cell in row:
        value = normalize(cell)

        if not value:
            continue

        if value in HEADER_WORDS:
            score += 2
        elif any(word in value for word in HEADER_WORDS):
            score += 1

    return score


def is_header_row(row):
    return header_score(row) >= 3


def same_header(row, header):
    if not row or not header:
        return False

    row_values = [normalize(x) for x in row]
    header_values = [normalize(x) for x in header]

    if row_values == header_values:
        return True

    matches = sum(
        1 for a, b in zip(row_values, header_values)
        if a and b and a == b
    )

    return matches >= max(2, int(len(header_values) * 0.7))


def extract_tables_from_pdf(pdf_bytes):
    """
    PDF ke har page se tables extract karta hai.
    Different table layouts ke liye multiple strategies try hoti hain.
    """
    pages_data = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:

        for page_number, page in enumerate(pdf.pages, start=1):

            page_tables = []

            strategies = [
                {
                    "vertical_strategy": "lines",
                    "horizontal_strategy": "lines",
                    "intersection_tolerance": 5,
                },
                {
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                    "snap_tolerance": 3,
                    "join_tolerance": 3,
                    "intersection_tolerance": 5,
                    "min_words_vertical": 2,
                    "min_words_horizontal": 1,
                },
            ]

            for settings in strategies:
                try:
                    tables = page.extract_tables(
                        table_settings=settings
                    )

                    for table in tables:
                        cleaned = [
                            clean_row(row)
                            for row in table
                            if row and not is_empty_row(row)
                        ]

                        if cleaned:
                            page_tables.append(cleaned)

                except Exception:
                    continue

            if page_tables:
                # Sabse useful table select karo.
                best_table = max(
                    page_tables,
                    key=lambda t: (
                        max(header_score(row) for row in t),
                        len(t)
                    )
                )

                pages_data.append({
                    "page": page_number,
                    "rows": best_table,
                    "source": "text"
                })

    return pages_data


def ocr_page_to_rows(page):
    """
    Scanned PDF page ke words ko OCR se read karke
    approximate rows aur columns banata hai.
    """
    pix = page.get_pixmap(
        matrix=fitz.Matrix(2, 2),
        alpha=False
    )

    image = Image.open(
        io.BytesIO(pix.tobytes("png"))
    )

    data = pytesseract.image_to_data(
        image,
        output_type=pytesseract.Output.DICT,
        config="--psm 6"
    )

    lines = defaultdict(list)

    for i, word in enumerate(data["text"]):
        word = clean_cell(word)

        if not word:
            continue

        confidence = data["conf"][i]

        try:
            if float(confidence) < 20:
                continue
        except (ValueError, TypeError):
            continue

        y = data["top"][i]
        x = data["left"][i]

        # Same horizontal line ke words ko group karo.
        line_key = round(y / 12)

        lines[line_key].append((x, word))

    rows = []

    for key in sorted(lines):
        words = sorted(lines[key], key=lambda item: item[0])

        cells = []
        current_cell = ""
        previous_x = None

        for x, word in words:

            if previous_x is not None and x - previous_x > 45:
                if current_cell:
                    cells.append(current_cell.strip())
                current_cell = word
            else:
                current_cell += " " + word

            previous_x = x

        if current_cell:
            cells.append(current_cell.strip())

        if cells:
            rows.append(cells)

    return rows


def extract_with_ocr(pdf_bytes):
    pages_data = []

    document = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    try:
        for page_number, page in enumerate(document, start=1):

            rows = ocr_page_to_rows(page)

            if rows:
                pages_data.append({
                    "page": page_number,
                    "rows": rows,
                    "source": "ocr"
                })

    finally:
        document.close()

    return pages_data


def build_final_table(pages_data):
    """
    Sabhi pages ka table combine karta hai.
    Repeated headings remove karta hai.
    Transaction rows ko date ke basis par delete nahi karta.
    """

    if not pages_data:
        raise ValueError(
            "PDF se koi readable table data nahi mila."
        )

    all_rows = []
    header = None

    # Sabse strong header identify karo.
    possible_headers = []

    for page in pages_data:
        for row in page["rows"]:
            score = header_score(row)

            if score >= 3:
                possible_headers.append((score, row))

    if possible_headers:
        possible_headers.sort(
            key=lambda item: item[0],
            reverse=True
        )

        header = possible_headers[0][1]

    if not header:
        raise ValueError(
            "Table headings confidently identify nahi hui. "
            "Is PDF ko verification ki zarurat hai."
        )

    column_count = len(header)

    for page in pages_data:
        for row in page["rows"]:

            row = clean_row(row)

            if is_empty_row(row):
                continue

            # Repeated page headings remove karo.
            if same_header(row, header):
                continue

            # OCR ya extraction mein extra blank cells remove karo.
            while len(row) > column_count and not row[-1]:
                row.pop()

            # Original columns se zyada cells ko delete mat karo.
            if len(row) > column_count:
                column_count = len(row)

            all_rows.append(row)

    if not all_rows:
        raise ValueError(
            "Header mil gaya, lekin table rows nahi mili."
        )

    # Extra columns hone par header ko extend karo.
    while len(header) < column_count:
        header.append(f"Column {len(header) + 1}")

    # Har row ko same number of columns mein rakho.
    final_rows = []

    for row in all_rows:
        row = row[:column_count]

        while len(row) < column_count:
            row.append("")

        final_rows.append(row)

    return header, final_rows


def create_excel(header, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Statement"

    # Header
    sheet.append(header)

    for cell in sheet[1]:
        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="244062"
        )
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    # Data rows
    for row in rows:
        sheet.append(row)

    # Readable spacing
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_cells in sheet.columns:

        column_letter = get_column_letter(
            column_cells[0].column
        )

        max_length = 0

        for cell in column_cells:
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True
            )

            value = str(cell.value or "")
            max_length = max(
                max_length,
                min(len(value), 60)
            )

        sheet.column_dimensions[column_letter].width = min(
            max(max_length + 4, 14),
            45
        )

    sheet.row_dimensions[1].height = 30

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)

    return output


@app.get("/")
def home():
    return {
        "message": "Universal PDF to Excel Engine is running"
    }


@app.get("/health")
def health():
    return {
        "status": "healthy"
    }


@app.post("/convert")
async def convert_pdf(file: UploadFile = File(...)):

    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(
            status_code=400,
            detail="Please upload a PDF file."
        )

    pdf_bytes = await file.read()

    if not pdf_bytes:
        raise HTTPException(
            status_code=400,
            detail="Uploaded PDF is empty."
        )

    try:
        # Step 1: Normal text-based extraction
        pages_data = extract_tables_from_pdf(pdf_bytes)

        extraction_mode = "text"

        # Step 2: OCR fallback
        if not pages_data:
            try:
                pages_data = extract_with_ocr(pdf_bytes)
                extraction_mode = "ocr"

            except Exception as ocr_error:
                raise ValueError(
                    "PDF mein readable table nahi mili. "
                    "OCR check karein: " + str(ocr_error)
                )

        # Step 3: Combine pages and remove repeated headers
        header, rows = build_final_table(pages_data)

        # Step 4: Generate Excel
        excel_file = create_excel(header, rows)

        filename = "Converted_Statement.xlsx"

        return StreamingResponse(
            excel_file,
            media_type=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            headers={
                "Content-Disposition":
                    f'attachment; filename="{filename}"',
                "X-Extraction-Mode": extraction_mode,
                "X-Extracted-Rows": str(len(rows))
            }
        )

    except Exception as error:
        raise HTTPException(
            status_code=422,
            detail=str(error)
        )