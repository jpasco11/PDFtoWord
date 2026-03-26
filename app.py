import os
import re
import uuid
import threading
import urllib.request
import urllib.error
import json

import pdfplumber
import pytesseract
from PIL import Image, ImageFilter, ImageEnhance
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor
from pdf2image import convert_from_path
from flask import Flask, request, jsonify, send_file
from werkzeug.utils import secure_filename

# On Linux (Render/Docker), Tesseract is installed system-wide
# No need to set tesseract_cmd — it's already in PATH
# POPPLER_PATH is also not needed on Linux

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "outputs")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def looks_like_heading(line: str) -> int:
    stripped = line.strip()
    if not stripped or len(stripped) > 120:
        return 0
    if stripped.isupper() and 3 < len(stripped) < 80:
        return 1
    words = stripped.split()
    if (len(words) <= 8
            and stripped[-1] not in ".,:;?!)}"
            and sum(1 for w in words if w[0].isupper()) / len(words) > 0.6):
        return 2
    return 0


def clean_text(text: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9\s.,;:()\-/%#@'\"!?]", "", text)
    cleaned = re.sub(r" {2,}", " ", cleaned).strip()
    KEEP_SHORT = {
        "a", "an", "in", "of", "to", "be", "at", "by", "or", "no",
        "as", "on", "it", "is", "do", "up", "so", "we", "he", "she",
        "its", "for", "the", "and", "not", "are", "was", "has", "had",
        "his", "her", "one", "two", "lot", "act", "r.a", "p.d", "no.",
        "ocl", "tct", "sec", "rep", "oct",
    }
    words = cleaned.split()
    while words and len(words[0]) <= 3 and words[0].lower().rstrip(".:,") not in KEEP_SHORT:
        words.pop(0)
    return " ".join(words)


def is_garbage_line(text: str) -> bool:
    stripped = text.strip()
    if not stripped or len(stripped) < 4:
        return True
    tokens = stripped.split()
    if not tokens:
        return True
    short_tokens = sum(1 for t in tokens if len(t) <= 2)
    if len(tokens) >= 3 and short_tokens / len(tokens) >= 0.70:
        return True
    return False


def correct_ocr_text(raw_text: str) -> str:
    if not ANTHROPIC_API_KEY:
        print("[correct_ocr_text] No API key set — skipping AI correction.")
        return raw_text

    prompt = (
        "You are an OCR correction assistant for Philippine legal land documents "
        "(OCT, TCT, CLOA, Certificate of Land Ownership Award). "
        "The text below was extracted via OCR from a scanned document. "
        "Fix any OCR errors you can identify. "
        "STRICT RULES: "
        "1. ALWAYS return text as output — never refuse, apologize, or explain. "
        "2. If a line is too garbled to fix, skip it (output empty line). "
        "3. If a word is unclear, leave it exactly as-is. "
        "4. NEVER write explanations, apologies, or commentary of any kind. "
        "5. Preserve all line breaks exactly. "
        "6. Output ONLY the corrected text, nothing else.\n\n"
        + raw_text
    )

    payload = json.dumps({
        "model": "claude-sonnet-4-20250514",
        "max_tokens": 2000,
        "messages": [{"role": "user", "content": prompt}]
    }).encode("utf-8")

    req = urllib.request.Request(
        "https://api.anthropic.com/v1/messages",
        data=payload,
        headers={
            "Content-Type": "application/json",
            "anthropic-version": "2023-06-01",
            "x-api-key": ANTHROPIC_API_KEY,
        },
        method="POST"
    )

    try:
        with urllib.request.urlopen(req, timeout=60) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            corrected = data["content"][0]["text"].strip()
            refusal_signals = [
                "i apologize", "i understand", "i cannot", "i'm unable",
                "doesn't contain", "no recognizable", "too garbled",
                "cannot provide", "please provide", "the text consists",
                "severely corrupted", "not possible to identify",
                "fragmented characters"
            ]
            if any(sig in corrected.lower() for sig in refusal_signals):
                print("[correct_ocr_text] AI refused — returning blank page.")
                return ""
            print("[correct_ocr_text] AI correction successful.")
            return corrected
    except urllib.error.HTTPError as e:
        print(f"[correct_ocr_text] HTTP {e.code}: {e.read().decode()}")
        return raw_text
    except Exception as e:
        print(f"[correct_ocr_text] Error: {e}")
        return raw_text


def add_table_to_doc(doc, table_data):
    if not table_data:
        return
    rows = len(table_data)
    cols = max(len(row) for row in table_data)
    if rows == 0 or cols == 0:
        return
    tbl = doc.add_table(rows=rows, cols=cols)
    tbl.style = "Table Grid"
    for r_idx, row in enumerate(table_data):
        for c_idx, cell_text in enumerate(row):
            if c_idx >= cols:
                break
            cell = tbl.rows[r_idx].cells[c_idx]
            cell.text = str(cell_text) if cell_text is not None else ""
            if r_idx == 0:
                for run in cell.paragraphs[0].runs:
                    run.bold = True
    doc.add_paragraph()


def add_page_separator(doc, page_num, total):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"-- Page {page_num} of {total} --")
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)


def is_scanned(path, sample_pages=3):
    with pdfplumber.open(path) as pdf:
        pages = pdf.pages[:sample_pages]
        total_chars = sum(len(p.extract_text() or "") for p in pages)
    return total_chars < 50


# ---------------------------------------------------------------------------
# Image pre-processing
# ---------------------------------------------------------------------------

def crop_border(img: Image.Image, percent: float = 0.03) -> Image.Image:
    w, h = img.size
    mx = int(w * percent)
    my = int(h * percent)
    return img.crop((mx, my, w - mx, h - my))


def preprocess_image(img: Image.Image) -> Image.Image:
    img = crop_border(img, percent=0.03)
    img = img.convert("L")
    img = ImageEnhance.Contrast(img).enhance(2.0)
    img = img.filter(ImageFilter.SHARPEN)
    img = img.filter(ImageFilter.UnsharpMask(radius=2, percent=150, threshold=3))
    return img


# ---------------------------------------------------------------------------
# Extraction
# ---------------------------------------------------------------------------

def extract_text_pdf(path):
    pages_data = []
    with pdfplumber.open(path) as pdf:
        total = len(pdf.pages)
        for i, page in enumerate(pdf.pages):
            blocks = []
            raw_tables = page.extract_tables()
            text = page.extract_text(layout=False) or ""
            for line in text.splitlines():
                stripped = line.strip()
                if not stripped:
                    blocks.append({"type": "space"})
                    continue
                hl = looks_like_heading(stripped)
                if hl:
                    blocks.append({"type": "heading", "level": hl, "text": stripped})
                else:
                    blocks.append({"type": "para", "text": stripped})
            pages_data.append({
                "page_num": i + 1,
                "total":    total,
                "blocks":   blocks,
                "tables":   raw_tables or [],
            })
    return pages_data


def extract_ocr_pdf(path):
    # On Linux, poppler_path is not needed
    images = convert_from_path(path, dpi=400)
    total  = len(images)
    pages_data = []
    custom_config = r"--oem 3 --psm 6 -c preserve_interword_spaces=1"

    for i, img in enumerate(images):
        img = preprocess_image(img)
        raw_text = pytesseract.image_to_string(img, lang="eng", config=custom_config)

        cleaned_lines = []
        for line in raw_text.splitlines():
            stripped = line.strip()
            if not stripped:
                cleaned_lines.append("")
                continue
            cleaned = clean_text(stripped)
            if not cleaned or is_garbage_line(cleaned):
                continue
            cleaned_lines.append(cleaned)

        page_text = "\n".join(cleaned_lines)
        print(f"[Page {i+1}] Sending to Claude for OCR correction...")
        corrected_text = correct_ocr_text(page_text)

        blocks = []
        for line in corrected_text.splitlines():
            stripped = line.strip()
            if not stripped:
                blocks.append({"type": "space"})
                continue
            hl = looks_like_heading(stripped)
            if hl:
                blocks.append({"type": "heading", "level": hl, "text": stripped})
            else:
                blocks.append({"type": "para", "text": stripped})

        pages_data.append({
            "page_num": i + 1,
            "total":    total,
            "blocks":   blocks,
            "tables":   [],
        })
    return pages_data


# ---------------------------------------------------------------------------
# DOCX writer
# ---------------------------------------------------------------------------

def write_docx(pages_data, output_path):
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    for page in pages_data:
        pn    = page["page_num"]
        total = page["total"]

        if pn > 1:
            doc.add_page_break()

        add_page_separator(doc, pn, total)

        for block in page["blocks"]:
            btype = block["type"]

            if btype == "space":
                last = doc.paragraphs[-1] if doc.paragraphs else None
                if last and last.text.strip():
                    doc.add_paragraph()

            elif btype == "heading":
                doc.add_heading(block["text"], level=block["level"])

            elif btype == "para":
                text  = block["text"]
                p     = doc.add_paragraph()
                parts = re.split(r"(\*\*.+?\*\*)", text)
                for part in parts:
                    m = re.match(r"\*\*(.+?)\*\*", part)
                    if m:
                        p.add_run(m.group(1)).bold = True
                    else:
                        p.add_run(part)

        for tbl_data in page.get("tables", []):
            if tbl_data:
                doc.add_paragraph("Table:", style="Heading 3")
                add_table_to_doc(doc, tbl_data)

    doc.save(output_path)


# ---------------------------------------------------------------------------
# Background job runner
# ---------------------------------------------------------------------------

jobs: dict = {}


def run_conversion(job_id: str, pdf_path: str, original_name: str):
    try:
        jobs[job_id]["status"]  = "running"
        jobs[job_id]["message"] = "Analysing PDF..."

        scanned = is_scanned(pdf_path)

        if scanned:
            jobs[job_id]["message"] = "Scanned PDF - running OCR and AI correction..."
            pages_data = extract_ocr_pdf(pdf_path)
        else:
            jobs[job_id]["message"] = "Extracting text..."
            pages_data = extract_text_pdf(pdf_path)

        jobs[job_id]["message"] = "Writing Word document..."
        base     = os.path.splitext(original_name)[0]
        out_name = f"{base}.docx"
        out_path = os.path.join(OUTPUT_FOLDER, f"{job_id}_{out_name}")
        write_docx(pages_data, out_path)

        jobs[job_id].update({
            "status":      "done",
            "message":     "Conversion complete!",
            "output_path": out_path,
            "filename":    out_name,
            "pages":       pages_data[-1]["total"] if pages_data else 0,
            "mode":        "OCR + AI correction" if scanned else "Text extraction",
        })

    except Exception as e:
        jobs[job_id]["status"]  = "error"
        jobs[job_id]["message"] = str(e)

    finally:
        try:
            os.remove(pdf_path)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    html_path = os.path.join(BASE_DIR, "index.html")
    with open(html_path, encoding="utf-8") as f:
        return f.read()


@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["file"]
    if not f.filename.lower().endswith(".pdf"):
        return jsonify({"error": "Only PDF files are supported"}), 400

    job_id   = str(uuid.uuid4())
    filename = secure_filename(f.filename)
    pdf_path = os.path.join(UPLOAD_FOLDER, f"{job_id}_{filename}")
    f.save(pdf_path)

    jobs[job_id] = {
        "status":      "queued",
        "message":     "Queued...",
        "output_path": None,
        "filename":    None,
    }

    # Process synchronously on Render to avoid job loss from sleep/restart
    run_conversion(job_id, pdf_path, filename)

    job = jobs[job_id]
    if job["status"] == "error":
        return jsonify({"error": job["message"]}), 500

    return jsonify({
        "job_id":   job_id,
        "status":   "done",
        "pages":    job.get("pages"),
        "mode":     job.get("mode"),
        "filename": job.get("filename"),
    })


@app.route("/status/<job_id>")
def status(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify({
        "status":  job["status"],
        "message": job["message"],
        "pages":   job.get("pages"),
        "mode":    job.get("mode"),
    })


@app.route("/download/<job_id>")
def download(job_id):
    job = jobs.get(job_id)
    if not job or job["status"] != "done":
        return jsonify({"error": "File not ready"}), 404
    return send_file(
        job["output_path"],
        as_attachment=True,
        download_name=job["filename"],
    )


if __name__ == "__main__":
    print("Starting PDF to Word converter...")
    print("Open http://localhost:5000 in your browser")
    app.run(debug=True, port=5000)
