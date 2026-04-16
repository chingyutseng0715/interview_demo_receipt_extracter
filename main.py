import sys
import os
import json
import base64
import urllib.request
import urllib.error
from pathlib import Path
from datetime import datetime

from pdf2image import convert_from_path
from PIL import Image
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


API_KEY = "UR API KEY HERE"


ANTHROPIC_API_URL = "https://api.anthropic.com/v1/messages"
MODEL             = "claude-haiku-4-5"
OUTPUT_FILE       = "receipts_summary.xlsx"

SYSTEM_PROMPT = """\
You are a receipt data-extraction assistant.
Given an image of a receipt, extract EXACTLY these fields and return ONLY
valid JSON — no markdown fences, no commentary:

{
  "store_name":      "<name at the top>",
  "transaction_id":  "<Trans number>",
  "register":        "<Register number>",
  "store_id":        "<Store number>",
  "total":           "<TOTAL amount, e.g. $65.39>",
  "card_type":       "<Card type, e.g. Debit / Credit>",
  "datetime":        "<date and time on the receipt, e.g. 04/15/2026 04:25:09 PM>"
}

If a field is not found, use null.
"""

def pil_to_base64(img):
    import io
    buf = io.BytesIO()
    img.save(buf, format="JPEG")
    return base64.b64encode(buf.getvalue()).decode()

def pdf_to_images(path):
    return convert_from_path(path, dpi=150)

def image_file_to_pil(path):
    return Image.open(path).convert("RGB")

def docx_to_images(path):
    import subprocess, tempfile
    with tempfile.TemporaryDirectory() as tmpdir:
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, path],
            check=True, capture_output=True
        )
        pdf_path = os.path.join(tmpdir, Path(path).stem + ".pdf")
        return pdf_to_images(pdf_path)

def load_file_as_images(path):
    ext = Path(path).suffix.lower()
    if ext == ".pdf":
        return pdf_to_images(path)
    elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".webp"):
        return [image_file_to_pil(path)]
    elif ext in (".docx", ".doc"):
        return docx_to_images(path)
    else:
        raise ValueError(f"Unsupported file type: {ext}")

def call_claude_vision(image):
    key = API_KEY.strip()

    if not key or key == "PASTE_YOUR_KEY_HERE":
        raise RuntimeError("You forgot to paste your API key into the script!")

    print(f"  DEBUG: using key starting with → {key[:15]}...")

    payload = {
        "model": MODEL,
        "max_tokens": 512,
        "system": SYSTEM_PROMPT,
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": "image/jpeg",
                            "data": pil_to_base64(image),
                        },
                    },
                    {"type": "text", "text": "Extract the receipt fields."},
                ],
            }
        ],
    }

    req = urllib.request.Request(
        ANTHROPIC_API_URL,
        data=json.dumps(payload).encode(),
        headers={
            "Content-Type": "application/json",
            "anthropic-version": "2023-06-01",
            "x-api-key": key,
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            result = json.loads(resp.read())
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"HTTP {e.code}: {e.read().decode()}")

    text = result["content"][0]["text"].strip()
    if text.startswith("```"):
        text = text.split("```")[1]
        if text.startswith("json"):
            text = text[4:]
    return json.loads(text)

def extract_from_file(path):
    print(f"  Processing: {path}")
    records = []
    for page_num, img in enumerate(load_file_as_images(path), 1):
        data = call_claude_vision(img)
        data["source_file"] = Path(path).name
        data["page"] = page_num
        records.append(data)
        print(f"    Page {page_num}: {data}")
    return records

COLUMN_ORDER = ["source_file", "page", "store_name", "transaction_id",
                "register", "store_id", "total", "card_type", "datetime"]
HEADER_LABELS = {
    "source_file": "Source File", "page": "Page", "store_name": "Store Name",
    "transaction_id": "Transaction ID", "register": "Register", "store_id": "Store ID",
    "total": "Total", "card_type": "Card Type", "datetime": "Date / Time",
}
COL_WIDTHS = {
    "source_file": 28, "page": 7, "store_name": 22, "transaction_id": 16,
    "register": 10, "store_id": 10, "total": 12, "card_type": 12, "datetime": 22,
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
ALT_FILL    = PatternFill("solid", fgColor="D6E4F0")
NORM_FONT   = Font(name="Arial", size=10)
THIN        = Side(style="thin", color="AAAAAA")
BORDER      = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER      = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT        = Alignment(horizontal="left", vertical="center", wrap_text=True)

def write_excel(records, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Receipts"

    ws.merge_cells("A1:" + get_column_letter(len(COLUMN_ORDER)) + "1")
    tc = ws["A1"]
    tc.value = f"Receipt Extraction Summary  —  {datetime.now():%Y-%m-%d %H:%M}"
    tc.font = Font(name="Arial", bold=True, size=13, color="1F4E79")
    tc.alignment = CENTER
    ws.row_dimensions[1].height = 24

    for ci, key in enumerate(COLUMN_ORDER, 1):
        c = ws.cell(row=2, column=ci, value=HEADER_LABELS[key])
        c.font = HEADER_FONT; c.fill = HEADER_FILL
        c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[2].height = 20

    for ri, rec in enumerate(records, 3):
        fill = ALT_FILL if ri % 2 == 1 else PatternFill()
        for ci, key in enumerate(COLUMN_ORDER, 1):
            val = rec.get(key) or "—"
            c = ws.cell(row=ri, column=ci, value=val)
            c.font = NORM_FONT; c.fill = fill; c.border = BORDER
            c.alignment = CENTER if key == "page" else LEFT
        ws.row_dimensions[ri].height = 18

    for ci, key in enumerate(COLUMN_ORDER, 1):
        ws.column_dimensions[get_column_letter(ci)].width = COL_WIDTHS[key]
    ws.freeze_panes = "A3"

    wb.save(output_path)
    print(f"\n✅  Saved: {output_path}  ({len(records)} record(s))")

def collect_files(args):
    files = []
    for arg in args:
        p = Path(arg)
        if p.is_dir():
            for ext in ("*.pdf", "*.png", "*.jpg", "*.jpeg", "*.docx"):
                files.extend(sorted(str(f) for f in p.glob(ext)))
        elif p.is_file():
            files.append(str(p))
        else:
            print(f"Warning: {arg} not found, skipping.")
    return files

def main():
    args = sys.argv[1:]
    if not args:
        print("Usage: python main.py file1.pdf file2.pdf")
        sys.exit(1)

    files = collect_files(args)
    if not files:
        print("No supported files found.")
        sys.exit(1)

    all_records = []
    for f in files:
        try:
            all_records.extend(extract_from_file(f))
        except Exception as e:
            print(f"  ERROR processing {f}: {e}")

    if all_records:
        write_excel(all_records, OUTPUT_FILE)
    else:
        print("No records extracted.")

if __name__ == "__main__":
    main()