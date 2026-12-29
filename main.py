import io
import re
from collections import Counter
from pathlib import Path

import pdfplumber
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, FileResponse
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

app = FastAPI()
app.add_middleware(CORSMiddleware, allow_origins=["*"],
                   allow_methods=["*"], allow_headers=["*"])

INDEX = Path(__file__).parent / "index.html"


def clean(v):
    return ILLEGAL_CHARACTERS_RE.sub("", " ".join(str(v or "").split()))


def bordered_rows(pdf):
    """Lines wali tables."""
    tables = [t for p in pdf.pages for t in p.extract_tables() if t and len(t[0]) > 1]
    if not tables:
        return []
    count = Counter()
    for t in tables:
        count[len(t[0])] += len(t)
    cols = count.most_common(1)[0][0]
    return [[clean(c) for c in r] for t in tables if len(t[0]) == cols for r in t]


def chunks(words, gap=8):
    """Paas-paas ke words ko ek cell banata hai."""
    out = []
    for w in sorted(words, key=lambda w: w["x0"]):
        if out and w["x0"] - out[-1]["x1"] <= gap:
            out[-1]["text"] += " " + w["text"]
            out[-1]["x1"] = w["x1"]
        else:
            out.append(dict(w))
    return out


def borderless_rows(pdf):
    """Bina lines wali tables: heading ki position se column tay hota hai."""
    keys = ("date", "narration", "description", "particulars", "debit", "credit",
            "withdrawal", "deposit", "balance", "amount", "qty", "rate", "item")
    header, rows = None, []
    for page in pdf.pages:
        lines = []
        for w in sorted(page.extract_words(), key=lambda w: w["top"]):
            if lines and w["top"] - lines[-1][0]["top"] <= 3:
                lines[-1].append(w)
            else:
                lines.append([w])
        started = False
        for line in lines:
            cells = chunks(line)
            text = " ".join(c["text"] for c in cells).lower()
            if sum(k in text for k in keys) >= 3 and len(cells) >= 3:
                if header is None:
                    header = cells
                    rows.append([clean(c["text"]) for c in cells])
                started = True
                continue
            if not started or re.fullmatch(r"page \d+( of \d+)?", text):
                continue
            row = [""] * len(header)
            for c in cells:
                i = min(range(len(header)), key=lambda i: max(
                    header[i]["x0"] - c["x1"], c["x0"] - header[i]["x1"], 0))
                row[i] = clean(row[i] + " " + c["text"])
            rows.append(row)
    return rows


@app.get("/")
def home():
    return FileResponse(INDEX)


@app.post("/convert")
def convert(file: UploadFile = File(...)):
    try:
        with pdfplumber.open(io.BytesIO(file.file.read())) as pdf:
            rows = bordered_rows(pdf) or borderless_rows(pdf)
    except Exception as e:
        raise HTTPException(400, f"PDF read nahi hui (kharab ya password wali ho sakti hai): {type(e).__name__}")
    if not rows:
        raise HTTPException(422, "Table nahi mili (scanned PDF ho sakti hai).")

    header = rows[0]
    wb = Workbook()
    ws = wb.active
    for r in [header] + [r for r in rows[1:] if r != header and any(r)]:
        ws.append(r)
        for cell in ws[ws.max_row]:
            cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for i in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(i)].width = 22

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return StreamingResponse(
        out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="converted.xlsx"'})
