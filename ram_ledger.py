"""
=====================================================================
 RAM LEDGER  -  ENGR-126 Project 21: Receipt Reader
 Photos of receipts become a verified expense tracker.
=====================================================================

How it works (the big picture)
------------------------------
  Reader A : Tesseract OCR  ->  Python OCR cleanup  ->  Gemma 4 (text only)
  Reader B : the original photo  ->  Gemma 4 vision   (never sees Reader A)
  Python   : compares both readers, checks the math with Decimal, checks the
             prices against the printed OCR text, repairs only values the math
             can prove, asks Gemma a follow-up question when it can't, and
             finally asks YOU when Gemma can't settle it either.

Only receipts that pass every check (or that you resolved yourself) are saved
as "verified". Only verified receipts reach the dashboard, Excel, charts, chat.

Everything runs locally:  Ollama (http://localhost:11434) + Tesseract.
Nothing is sent to the internet.

Install (PyCharm terminal, Python 3.11 interpreter):
    pip install customtkinter pillow opencv-python pytesseract pandas openpyxl matplotlib numpy
Plus Tesseract OCR for Windows (UB Mannheim installer) and Ollama with Gemma 4:
    ollama pull gemma4:12b

Run: right-click this file in PyCharm -> Run 'ram_ledger'
"""

# =====================================================================
# SECTION 0 - IMPORTS
# =====================================================================
import base64
import hashlib
import io
import itertools
import json
import os
import queue
import re
import shutil
import sys
import threading
import time
import urllib.error
import urllib.request
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from difflib import SequenceMatcher
from pathlib import Path

missing_packages = []
try:
    import numpy as np
except ImportError:
    missing_packages.append("numpy")
try:
    from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps
except ImportError:
    missing_packages.append("pillow")
try:
    import cv2
except ImportError:
    missing_packages.append("opencv-python")
try:
    import pytesseract
except ImportError:
    pytesseract = None          # Reader A will report this instead of crashing
try:
    import pandas as pd
except ImportError:
    missing_packages.append("pandas")
try:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    missing_packages.append("openpyxl")
try:
    import matplotlib
    from matplotlib.figure import Figure
except ImportError:
    missing_packages.append("matplotlib")

# The GUI libraries are imported separately so the engine (readers,
# verification, Excel) can still be tested on a computer without a screen.
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox
    import customtkinter as ctk
except ImportError:
    ctk = None


# =====================================================================
# SECTION 1 - SETTINGS AND CONSTANTS
# =====================================================================
APP_NAME = "Ram Ledger"
SCRIPT_FOLDER = Path(__file__).resolve().parent
DATA_FOLDER = SCRIPT_FOLDER / "ram_ledger_data"          # all saved data lives here
SAMPLE_IMAGE_FOLDER = SCRIPT_FOLDER / "sample_receipts"   # generated test receipts
SETTINGS_FILE = DATA_FOLDER / "settings.json"

# Two separate data sets so sample data never mixes with your real receipts.
DATASETS = {"Sample data": "sample", "My receipts": "real"}

OLLAMA_URL = "http://localhost:11434"
PREFERRED_MODELS = ["gemma4:12b", "gemma4:e4b", "gemma4:26b", "gemma4:e2b", "gemma4:latest"]
OLLAMA_TIMEOUT_SECONDS = 600
VISION_MAX_SIDE = 1600      # photos are shrunk to this size before Gemma sees them

CATEGORIES = ["Groceries", "Dining", "Transportation/Gas", "School Supplies",
              "Household", "Entertainment", "Health/Pharmacy", "Other"]
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}

CENT = Decimal("0.01")
UNUSUAL_TOTAL = Decimal("500.00")       # totals above this get a "please check"
MAX_TAX_RATE = Decimal("0.15")          # tax above 15% of subtotal is suspicious

# Colors
VCU_GOLD = "#F8B300"
VCU_GOLD_DARK = "#C98E00"
STATUS_GREEN = "#2fbf71"
STATUS_YELLOW = "#f2c230"
STATUS_RED = "#e5484d"
STATUS_GREY = "#8a8a8a"
SURFACE = "#1a1a19"
SURFACE_2 = "#242423"
TEXT_PRIMARY = "#f0efec"
TEXT_SECONDARY = "#c3c2b7"
# Chart colors: one fixed color per category (never re-assigned by rank).
CATEGORY_COLORS = dict(zip(CATEGORIES, ["#3987e5", "#d95926", "#199e70", "#c98500",
                                        "#d55181", "#0ca30c", "#9085e9", "#e66767"]))
SERIES_COLOR = "#3987e5"

# Field status -> (label, color). Green = verified, Yellow = review, Red = error.
STATUS_STYLE = {
    "verified":   ("Verified", STATUS_GREEN),
    "repaired":   ("Auto-repaired", STATUS_GREEN),
    "calculated": ("Calculated (not read)", STATUS_GREEN),
    "user":       ("Entered by you", STATUS_GREEN),
    "review":     ("Needs review", STATUS_YELLOW),
    "confirmed":  ("Confirmed by you", STATUS_GREEN),
    "error":      ("Error / unresolved", STATUS_RED),
    "info":       ("Note", STATUS_GREY),
}

RECEIPT_STATUS_COLORS = {"new": STATUS_GREY, "read": STATUS_GREY, "ready": STATUS_GREEN,
                         "verified": STATUS_GREEN, "needs_review": STATUS_YELLOW,
                         "error": STATUS_RED}


def load_settings():
    """Read settings.json (model choice, Tesseract path). Returns a dict."""
    try:
        return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


def save_settings(settings):
    DATA_FOLDER.mkdir(parents=True, exist_ok=True)
    SETTINGS_FILE.write_text(json.dumps(settings, indent=2), encoding="utf-8")


# =====================================================================
# SECTION 2 - MONEY, DATE AND TEXT HELPERS  (Decimal only - never float)
# =====================================================================
def to_money(value):
    """Turn '$3.49', '3,49', '-1.50', '1.50-', '(1.50)' into Decimal('3.49').
    Returns None if the text is not a clear money value (we never guess)."""
    if value is None:
        return None
    if isinstance(value, Decimal):
        return value.quantize(CENT, ROUND_HALF_UP)
    if isinstance(value, int):
        return Decimal(value).quantize(CENT)
    text = str(value).strip().upper().replace("USD", "").replace("$", "").replace(" ", "")
    if not text:
        return None
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative, text = True, text[1:-1]
    if text.endswith("-"):
        negative, text = True, text[:-1]
    if text.startswith("-"):
        negative, text = True, text[1:]
    if re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d{2})?", text):      # 1,234.56
        text = text.replace(",", "")
    elif re.fullmatch(r"\d+,\d{2}", text):                     # 3,49 (comma decimal)
        text = text.replace(",", ".")
    if not re.fullmatch(r"\d+(\.\d{1,2})?", text):
        return None
    amount = Decimal(text).quantize(CENT, ROUND_HALF_UP)
    return -amount if negative else amount


def money_text(amount):
    """Decimal -> '$3.49' for display. None -> '—'."""
    if amount is None:
        return "—"
    if amount < 0:
        return f"-${-amount:,.2f}"
    return f"${amount:,.2f}"


def money_str(amount):
    """Decimal -> '3.49' for storing in JSON. None -> ''."""
    return "" if amount is None else f"{amount:.2f}"


def to_cents(amount):
    """Decimal dollars -> whole cents (int). Exact, used inside pandas."""
    return int((amount * 100).to_integral_value(ROUND_HALF_UP))


def cents_to_money(cents):
    return (Decimal(int(cents)) / 100).quantize(CENT)


DATE_FORMATS = ["%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y", "%m-%d-%y", "%Y-%m-%d", "%Y/%m/%d",
                "%m.%d.%Y", "%m.%d.%y", "%b %d %Y", "%B %d %Y", "%d %b %Y", "%d %B %Y"]
DATE_PATTERN = re.compile(r"\b\d{1,4}[/\-.]\d{1,2}[/\-.]\d{2,4}\b")
WORD_DATE_PATTERN = re.compile(r"\b[A-Za-z]{3,9}\.? \d{1,2},? \d{4}\b|\b\d{1,2} [A-Za-z]{3,9}\.? \d{4}\b")


def parse_receipt_date(text):
    """Parse a date written on a receipt (US style first). Returns a date or None."""
    if not text:
        return None
    text = str(text).strip()
    pieces = DATE_PATTERN.findall(text) + WORD_DATE_PATTERN.findall(text) + [text]
    for piece in pieces:
        piece = piece.replace(",", " ").replace(".", " ") if re.search("[A-Za-z]", piece) else piece
        piece = re.sub(r"\s+", " ", piece).strip()
        for fmt in DATE_FORMATS:
            try:
                return datetime.strptime(piece, fmt).date()
            except ValueError:
                continue
    return None


def date_problem(receipt_date):
    """Return a short problem description for an impossible date, or None."""
    if receipt_date is None:
        return "no date"
    if receipt_date > date.today() + timedelta(days=1):
        return "date is in the future"
    if receipt_date.year < 2000:
        return "date is before 2000"
    return None


MONEY_IN_TEXT = re.compile(r"(?<![\d.,])-?\$?\s?\d{1,4}(?:,\d{3})*[.,]\d{2}(?![\d])")


def money_values_in_text(text):
    """Every money-looking number printed in a block of text, as Decimals."""
    values = set()
    for match in MONEY_IN_TEXT.findall(text or ""):
        value = to_money(match)
        if value is not None:
            values.add(abs(value))
    return values


def dates_in_text(text):
    found = set()
    for piece in DATE_PATTERN.findall(text or "") + WORD_DATE_PATTERN.findall(text or ""):
        parsed = parse_receipt_date(piece)
        if parsed:
            found.add(parsed)
    return found


def normalize_name(text):
    return re.sub(r"[^a-z0-9 ]", "", str(text or "").lower()).strip()


def name_similarity(first, second):
    first, second = normalize_name(first), normalize_name(second)
    if not first or not second:
        return 0.0
    if first in second or second in first:
        return 0.9
    return SequenceMatcher(None, first, second).ratio()


def file_hash(path):
    """Short fingerprint of an image file - used to stop duplicate imports."""
    return hashlib.sha1(Path(path).read_bytes()).hexdigest()[:12]


def read_image_cv2(path):
    """cv2.imread can't open paths with special characters on Windows,
    so read the bytes ourselves and decode them."""
    data = np.fromfile(str(path), dtype=np.uint8)
    image = cv2.imdecode(data, cv2.IMREAD_COLOR)
    if image is None:
        raise ValueError(f"Could not open image: {Path(path).name}")
    return image


# =====================================================================
# SECTION 3 - SAMPLE RECEIPTS  (drawn with Pillow - no real receipts needed)
# =====================================================================
# Each sample is a fictional test receipt. Some have photo problems on purpose
# (rotation, shadow, blur, a smudge over the tax) to test both readers.
SAMPLE_RECEIPTS = [
    {"file": "01_walmart_groceries.png", "store": "Walmart", "lines": ["Supercenter #1824", "Richmond, VA 23220"],
     "date": "11/15/2026", "time": "14:32", "category": "Groceries", "style": "clean",
     "items": [("Milk", "3.49"), ("Bread", "2.99"), ("Eggs", "4.29"), ("Apples", "5.99")], "tax": "1.01"},
    {"file": "02_kroger_groceries.png", "store": "Kroger", "lines": ["Store 527", "Richmond, VA 23221"],
     "date": "11/03/2026", "time": "18:05", "category": "Groceries", "style": "clean",
     "items": [("Bananas", "1.87"), ("Chicken Breast", "8.64"), ("Rice 5 LB", "4.29"), ("Spinach", "2.99"),
               ("Greek Yogurt", "5.49"), ("Kroger Savings", "-1.50")], "tax_rate": "0.01"},
    {"file": "03_chipotle_dining.png", "store": "Chipotle", "lines": ["W Broad St", "Richmond, VA 23220"],
     "date": "11/08/2026", "time": "12:47", "category": "Dining", "style": "rotated",
     "items": [("Burrito Bowl", "11.25"), ("Chips & Guac", "5.10"), ("Fountain Drink", "3.15")], "tax_rate": "0.135"},
    {"file": "04_target_household.png", "store": "Target", "lines": ["Store T-2780", "Richmond, VA 23230"],
     "date": "11/10/2026", "time": "16:20", "category": "Household", "style": "shadow",
     "items": [("Paper Towels 6PK", "12.99"), ("Dish Soap", "3.79"), ("Laundry Pods", "13.99"),
               ("Trash Bags", "9.49")], "tax_rate": "0.06"},
    {"file": "05_campus_bookstore_supplies.png", "store": "VCU Barnes & Noble", "lines": ["Campus Bookstore", "Richmond, VA 23284"],
     "date": "11/12/2026", "time": "10:02", "category": "School Supplies", "style": "clean",
     "items": [("Engineering Notebook", "7.95"), ("Graph Paper Pad", "4.50"), ("TI-84 Plus CE", "149.99"),
               ("Highlighters 4PK", "3.99")], "tax_rate": "0.06"},
    {"file": "06_wawa_gas.png", "store": "Wawa", "lines": ["Store 8312", "Richmond, VA 23223"],
     "date": "11/14/2026", "time": "07:51", "category": "Transportation/Gas", "style": "faded",
     "items": [("Unleaded 9.874 GAL", "31.19"), ("Coffee 16oz", "2.19")], "tax": "0.13"},
    {"file": "07_cvs_pharmacy.png", "store": "CVS Pharmacy", "lines": ["Store 4471", "Richmond, VA 23219"],
     "date": "10/28/2026", "time": "19:13", "category": "Health/Pharmacy", "style": "clean",
     "items": [("Ibuprofen 200mg", "8.99"), ("Bandages", "4.79"), ("Vitamin D3", "10.49"), ("Tissues", "2.29")],
     "tax_rate": "0.06"},
    {"file": "08_starbucks_smudged_tax.png", "store": "Starbucks", "lines": ["Cary St", "Richmond, VA 23220"],
     "date": "11/17/2026", "time": "08:14", "category": "Dining", "style": "smudged_tax",
     "items": [("Caffe Latte Grande", "5.75"), ("Blueberry Muffin", "3.45")], "tax_rate": "0.135"},
    {"file": "09_walmart_october.png", "store": "Walmart", "lines": ["Supercenter #1824", "Richmond, VA 23220"],
     "date": "10/20/2026", "time": "20:41", "category": "Groceries", "style": "clean",
     "items": [("Pasta", "1.48"), ("Pasta Sauce", "2.97"), ("Ground Beef", "6.47"), ("Shredded Cheese", "2.88")],
     "tax_rate": "0.01"},
    {"file": "10_movie_theater.png", "store": "Movieland Cinema", "lines": ["Boulevard", "Richmond, VA 23230"],
     "date": "11/01/2026", "time": "21:30", "category": "Entertainment", "style": "clean",
     "items": [("Movie Ticket", "12.50"), ("Popcorn Large", "8.75")], "tax_rate": "0.06"},
]


def load_font(size, bold=False):
    """Find a monospace font (Consolas/Courier on Windows). Falls back to Pillow's font."""
    names = (["consolab.ttf", "courbd.ttf", "DejaVuSansMono-Bold.ttf", "LiberationMono-Bold.ttf"] if bold
             else ["consola.ttf", "cour.ttf", "DejaVuSansMono.ttf", "LiberationMono-Regular.ttf"])
    folders = ["", "C:/Windows/Fonts/", "/usr/share/fonts/truetype/dejavu/",
               "/usr/share/fonts/truetype/liberation/"]
    for name in names:
        for folder in folders:
            try:
                return ImageFont.truetype(folder + name, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def sample_totals(sample):
    """Work out subtotal/tax/total for a sample receipt with Decimal."""
    subtotal = sum((Decimal(price) for _, price in sample["items"]), Decimal("0.00"))
    if "tax" in sample:
        tax = Decimal(sample["tax"])
    else:
        tax = (subtotal * Decimal(sample["tax_rate"])).quantize(CENT, ROUND_HALF_UP)
    return subtotal.quantize(CENT), tax, (subtotal + tax).quantize(CENT)


def draw_sample_receipt(sample):
    """Draw one receipt on paper, then 'photograph' it with the chosen style."""
    font = load_font(26)
    font_bold = load_font(30, bold=True)
    font_title = load_font(42, bold=True)
    width, line_height, margin = 640, 36, 34
    columns = 34
    subtotal, tax, total = sample_totals(sample)

    rows = []   # (left text, right-aligned price, font, centered, is_tax_row)
    rows.append((sample["store"].upper(), "", font_title, True, False))
    for line in sample["lines"]:
        rows.append((line, "", font, True, False))
    rows.append(("", "", font, False, False))
    rows.append((f"DATE {sample['date']}", sample["time"], font, False, False))
    rows.append(("-" * columns, "", font, False, False))
    for name, price in sample["items"]:
        price_text = f"{Decimal(price):.2f}" if Decimal(price) >= 0 else f"{-Decimal(price):.2f}-"
        rows.append((name.upper()[:columns - 11], price_text, font, False, False))
    rows.append(("-" * columns, "", font, False, False))
    rows.append(("SUBTOTAL", f"{subtotal:.2f}", font, False, False))
    tax_label = "TAX" if "tax_rate" not in sample else f"TAX {Decimal(sample['tax_rate']) * 100:.1f}%"
    rows.append((tax_label, f"{tax:.2f}", font, False, True))
    rows.append(("TOTAL", f"{total:.2f}", font_bold, False, False))
    rows.append(("", "", font, False, False))
    rows.append(("VISA ****4821", f"{total:.2f}", font, False, False))
    rows.append(("", "", font, False, False))
    rows.append(("SAMPLE RECEIPT - TEST DATA", "", font, True, False))
    rows.append(("THANK YOU FOR SHOPPING", "", font, True, False))

    height = margin * 2 + line_height * len(rows) + 20
    paper = Image.new("RGB", (width, height), (250, 249, 244))
    draw = ImageDraw.Draw(paper)
    ink = (120, 120, 120) if sample["style"] == "faded" else (25, 25, 25)
    y = margin
    tax_box = None
    for left, right, row_font, centered, is_tax_row in rows:
        text_width = draw.textlength(left, font=row_font)
        draw.text(((width - text_width) / 2 if centered else margin, y), left, fill=ink, font=row_font)
        if right:
            draw.text((width - margin - draw.textlength(right, font=row_font), y), right, fill=ink, font=row_font)
        if is_tax_row:
            tax_box = (width - margin - 150, y - 4, width - margin + 6, y + line_height)
        y += line_height + (10 if row_font is font_title else 0)

    if sample["style"] == "smudged_tax" and tax_box:
        # A coffee stain over the tax amount: the tax is printed but unreadable.
        smudge = Image.new("L", paper.size, 0)
        ImageDraw.Draw(smudge).ellipse(tax_box, fill=255)
        smudge = smudge.filter(ImageFilter.GaussianBlur(6))
        stain = Image.new("RGB", paper.size, (105, 80, 55))
        paper = Image.composite(stain, paper, smudge)

    # Place the paper on a darker "desk" so it looks like a photo.
    desk = Image.new("RGB", (width + 160, height + 160), (92, 84, 74))
    angle = 4 if sample["style"] == "rotated" else 0
    if angle:
        paper = paper.rotate(angle, expand=True, fillcolor=(92, 84, 74), resample=Image.BICUBIC)
    desk.paste(paper, ((desk.width - paper.width) // 2, (desk.height - paper.height) // 2))
    photo = np.asarray(desk).astype(np.float32)

    if sample["style"] == "shadow":       # darker on the left side, like a hand shadow
        gradient = np.linspace(0.55, 1.0, photo.shape[1])[None, :, None]
        photo = photo * gradient
    noise = np.random.default_rng(len(sample["file"])).normal(0, 6, photo.shape)
    photo = np.clip(photo + noise, 0, 255).astype(np.uint8)
    result = Image.fromarray(photo)
    if sample["style"] == "faded":
        result = result.filter(ImageFilter.GaussianBlur(1.3))
    return result


def create_sample_receipts(folder=SAMPLE_IMAGE_FOLDER):
    """Create the sample receipt images plus an answer key (the true values)."""
    folder.mkdir(parents=True, exist_ok=True)
    answer_key = {}
    for sample in SAMPLE_RECEIPTS:
        image_path = folder / sample["file"]
        if not image_path.exists():
            draw_sample_receipt(sample).save(image_path)
        subtotal, tax, total = sample_totals(sample)
        answer_key[sample["file"]] = {
            "store": sample["store"], "date": parse_receipt_date(sample["date"]).isoformat(),
            "category": sample["category"],
            "items": [{"name": n, "price": p} for n, p in sample["items"]],
            "subtotal": money_str(subtotal), "tax": money_str(tax), "total": money_str(total),
            "photo_problem": sample["style"]}
    (folder / "answer_key.json").write_text(json.dumps(answer_key, indent=2), encoding="utf-8")
    return sorted(folder / s["file"] for s in SAMPLE_RECEIPTS)


def load_answer_key():
    try:
        return json.loads((SAMPLE_IMAGE_FOLDER / "answer_key.json").read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}


# =====================================================================
# SECTION 4 - LEDGER STORAGE  (one JSON file per data set)
# =====================================================================
def dataset_folder(dataset_key):
    folder = DATA_FOLDER / dataset_key
    (folder / "images").mkdir(parents=True, exist_ok=True)
    (folder / "inbox").mkdir(parents=True, exist_ok=True)
    return folder


def load_ledger(dataset_key):
    path = dataset_folder(dataset_key) / "ledger.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data.get("receipts", {})
    except FileNotFoundError:
        return {}
    except (OSError, json.JSONDecodeError) as error:
        backup = path.with_suffix(".broken.json")
        shutil.copy(path, backup)
        print(f"Ledger file was damaged ({error}); a copy was saved as {backup.name}")
        return {}


def save_ledger(dataset_key, receipts):
    """Write to a temporary file first, then swap - a crash can't corrupt the ledger."""
    path = dataset_folder(dataset_key) / "ledger.json"
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps({"version": 1, "receipts": receipts}, indent=2), encoding="utf-8")
    os.replace(temp, path)


def new_receipt_record(image_path, dataset_key, source):
    """Copy an image into the data set and create its empty record.
    Returns (record, message). record is None if it's a duplicate image."""
    image_path = Path(image_path)
    receipt_id = file_hash(image_path)
    stored_name = f"{receipt_id}{image_path.suffix.lower()}"
    destination = dataset_folder(dataset_key) / "images" / stored_name
    if not destination.exists():
        shutil.copy2(image_path, destination)
    record = {
        "id": receipt_id, "file_name": image_path.name, "image_file": stored_name,
        "source": source, "imported_at": datetime.now().isoformat(timespec="seconds"),
        "status": "new", "reader_a": None, "reader_b": None, "followups": [],
        "injected_errors": [], "user_overrides": {}, "confirmed_keys": [],
        "accept_inconsistent": False, "verification": None, "final": None, "saved_at": None,
    }
    return record, f"Imported {image_path.name}"


def record_image_path(record, dataset_key):
    return dataset_folder(dataset_key) / "images" / record["image_file"]


# =====================================================================
# SECTION 5 - GEMMA 4 THROUGH OLLAMA  (local HTTP, standard library only)
# =====================================================================
def ollama_installed_models():
    """List the models Ollama has downloaded. Returns [] if Ollama isn't running."""
    try:
        with urllib.request.urlopen(f"{OLLAMA_URL}/api/tags", timeout=3) as response:
            data = json.loads(response.read().decode("utf-8"))
        return sorted(model["name"] for model in data.get("models", []))
    except (urllib.error.URLError, OSError, ValueError):
        return []


def choose_default_model(installed, saved_choice=None):
    if saved_choice and saved_choice in installed:
        return saved_choice
    for name in PREFERRED_MODELS:
        if name in installed:
            return name
    gemma = [name for name in installed if name.startswith("gemma4")]
    return gemma[0] if gemma else PREFERRED_MODELS[0]


def image_to_base64(image_path, max_side=VISION_MAX_SIDE):
    """Shrink a photo (keeps detail, saves time) and encode it for Ollama."""
    with Image.open(image_path) as image:
        image = ImageOps.exif_transpose(image).convert("RGB")
        image.thumbnail((max_side, max_side))
        buffer = io.BytesIO()
        image.save(buffer, format="JPEG", quality=92)
    return base64.b64encode(buffer.getvalue()).decode("ascii")


def ask_gemma(prompt, model, image_path=None, schema=None):
    """Send one request to the local Gemma 4 model and return its text answer.
    - image_path: if given, Gemma looks at that photo (vision).
    - schema: a JSON schema; Ollama then forces the answer into that shape.
    Each call is a brand-new conversation, so nothing leaks between readers."""
    message = {"role": "user", "content": prompt}
    if image_path:
        message["images"] = [image_to_base64(image_path)]
    payload = {"model": model, "messages": [message], "stream": False,
               "options": {"temperature": 0}, "think": False}
    if schema:
        payload["format"] = schema

    def post(body):
        request = urllib.request.Request(f"{OLLAMA_URL}/api/chat", data=json.dumps(body).encode("utf-8"),
                                         headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(request, timeout=OLLAMA_TIMEOUT_SECONDS) as response:
            return json.loads(response.read().decode("utf-8"))

    try:
        data = post(payload)
    except urllib.error.HTTPError as error:
        details = error.read().decode("utf-8", "replace")
        if "think" in details.lower():           # older Ollama: no 'think' option
            payload.pop("think")
            data = post(payload)
        elif "not found" in details.lower():
            raise RuntimeError(f"Model '{model}' is not installed. Run: ollama pull {model}") from None
        else:
            raise RuntimeError(f"Ollama error {error.code}: {details[:300]}") from None
    except urllib.error.URLError:
        raise RuntimeError("Can't reach Ollama at localhost:11434. Start the Ollama app and try again.") from None
    return data.get("message", {}).get("content", "")


def parse_json_answer(text):
    """Read Gemma's JSON answer. If extra words sneak in, take the {...} part."""
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        start, end = text.find("{"), text.rfind("}")
        if start >= 0 and end > start:
            return json.loads(text[start:end + 1])
        raise ValueError("Gemma did not return valid JSON")


# The exact structure BOTH readers must return. Money is text, so Python
# (not Gemma) turns it into numbers. Tax lines are a list so Python adds them.
RECEIPT_SCHEMA = {
    "type": "object",
    "properties": {
        "store": {"type": "string"},
        "date_as_printed": {"type": "string"},
        "category": {"type": "string", "enum": CATEGORIES},
        "items": {"type": "array", "items": {
            "type": "object",
            "properties": {"name": {"type": "string"}, "price": {"type": "string"}},
            "required": ["name", "price"]}},
        "subtotal": {"type": "string"},
        "tax_lines": {"type": "array", "items": {"type": "string"}},
        "total": {"type": "string"},
        "unreadable_notes": {"type": "string"},
    },
    "required": ["store", "date_as_printed", "category", "items", "subtotal", "tax_lines", "total",
                 "unreadable_notes"],
}

EXTRACTION_RULES = f"""Return ONLY JSON with these fields:
- store: the store name as printed.
- date_as_printed: the transaction date exactly as printed (for example 11/15/2026).
- category: the best match from {CATEGORIES}.
- items: every purchased product line, with its price copied exactly as printed (for example "3.49").
  A discount or coupon line is an item with a negative price (for example "-1.50").
  Do NOT list SUBTOTAL, TAX, TOTAL, payment card, CHANGE or BALANCE lines as items.
- subtotal: the SUBTOTAL amount as printed.
- tax_lines: each tax amount as printed (usually one). Empty list if no tax is readable.
- total: the TOTAL amount as printed.
- unreadable_notes: describe any part of the receipt you could not read.
Strict rules: never guess, never calculate, never fill in a missing number.
If a value is missing or unreadable, use an empty string "" (or an empty list)."""


def normalize_reader_output(raw):
    """Turn Gemma's JSON into clean fields. Money is checked by Python here;
    anything that is not a clear number is kept as 'unparseable' and left blank."""
    unparseable = []

    def money_field(text, label):
        value = to_money(text)
        if text not in (None, "") and value is None:
            unparseable.append(f"{label}: '{text}'")
        return money_str(value)

    items = []
    for index, item in enumerate(raw.get("items") or []):
        if not isinstance(item, dict):
            continue
        name = str(item.get("name", "")).strip()
        price = money_field(str(item.get("price", "")).strip(), f"item {index + 1} price")
        if name or price:
            items.append({"name": name or f"Item {index + 1}", "price": price})

    tax_values = [to_money(t) for t in (raw.get("tax_lines") or []) if str(t).strip()]
    for text, value in zip(raw.get("tax_lines") or [], tax_values):
        if value is None:
            unparseable.append(f"tax: '{text}'")
    good_taxes = [v for v in tax_values if v is not None]
    tax = money_str(sum(good_taxes, Decimal("0.00"))) if good_taxes else ""   # Python adds tax lines

    date_text = str(raw.get("date_as_printed", "")).strip()
    parsed_date = parse_receipt_date(date_text)
    category = raw.get("category") if raw.get("category") in CATEGORIES else "Other"
    return {
        "store": str(raw.get("store", "")).strip(),
        "date_as_printed": date_text,
        "date": parsed_date.isoformat() if parsed_date else "",
        "category": category,
        "items": items,
        "subtotal": money_field(str(raw.get("subtotal", "")).strip(), "subtotal"),
        "tax": tax,
        "tax_lines": [str(t) for t in (raw.get("tax_lines") or [])],
        "total": money_field(str(raw.get("total", "")).strip(), "total"),
        "notes": str(raw.get("unreadable_notes", "")).strip(),
        "unparseable": unparseable,
    }


# =====================================================================
# SECTION 6 - READER A:  TESSERACT OCR -> PYTHON CLEANUP -> GEMMA 4 TEXT
# =====================================================================
def find_tesseract(saved_path=None):
    """Locate tesseract.exe. Returns the path or None."""
    candidates = [saved_path, os.environ.get("TESSERACT_CMD"), shutil.which("tesseract"),
                  r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                  r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
                  os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe")]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return str(candidate)
    return None


def estimate_skew_angle(binary_text_image):
    """Try small rotations; the right one makes text rows line up, which gives
    the sharpest row-by-row ink profile. Returns degrees."""
    small = binary_text_image
    scale = 600 / max(small.shape)
    if scale < 1:
        small = cv2.resize(small, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)
    height, width = small.shape
    center = (width / 2, height / 2)
    best_angle, best_score = 0.0, -1.0
    for angle in np.arange(-10, 10.5, 0.5):
        matrix = cv2.getRotationMatrix2D(center, float(angle), 1.0)
        rotated = cv2.warpAffine(small, matrix, (width, height), flags=cv2.INTER_NEAREST, borderValue=0)
        row_ink = rotated.sum(axis=1).astype(np.float64)
        score = float(np.sum(np.diff(row_ink) ** 2))
        if score > best_score:
            best_angle, best_score = float(angle), score
    return best_angle


def preprocess_for_ocr(image_path):
    """OpenCV cleanup so Tesseract can read better. Returns (images, steps).
    images = {"binary": ..., "gray": ...} - we OCR both and keep the better one."""
    steps = []
    image = read_image_cv2(image_path)
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    steps.append(f"Loaded {gray.shape[1]}x{gray.shape[0]} photo, converted to grayscale")

    # 1) Crop to the paper: the receipt is usually the largest bright region.
    blurred = cv2.GaussianBlur(gray, (9, 9), 0)
    _, bright = cv2.threshold(blurred, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    contours, _ = cv2.findContours(bright, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if contours:
        largest = max(contours, key=cv2.contourArea)
        x, y, w, h = cv2.boundingRect(largest)
        if w * h > 0.2 * gray.size and (w < gray.shape[1] * 0.98 or h < gray.shape[0] * 0.98):
            gray = gray[y:y + h, x:x + w]
            steps.append(f"Cropped to the receipt paper ({w}x{h})")

    # 2) Enlarge small photos - Tesseract likes letters ~30 px tall.
    if gray.shape[1] < 1200:
        factor = 1200 / gray.shape[1]
        gray = cv2.resize(gray, None, fx=factor, fy=factor, interpolation=cv2.INTER_CUBIC)
        steps.append(f"Enlarged {factor:.1f}x")

    # 3) Straighten a tilted receipt.
    _, ink = cv2.threshold(gray, 0, 1, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
    angle = estimate_skew_angle(ink.astype(np.uint8))
    if abs(angle) >= 0.5:
        height, width = gray.shape
        matrix = cv2.getRotationMatrix2D((width / 2, height / 2), angle, 1.0)
        gray = cv2.warpAffine(gray, matrix, (width, height), flags=cv2.INTER_CUBIC,
                              borderMode=cv2.BORDER_REPLICATE)
        steps.append(f"Straightened by {angle:+.1f} degrees")

    # 4) Even out shadows and make black-on-white text.
    gray = cv2.fastNlMeansDenoising(gray, None, 10, 7, 21) if gray.size < 6_000_000 else gray
    binary = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 41, 15)
    steps.append("Removed noise and applied adaptive threshold (handles shadows)")
    return {"binary": binary, "gray": gray}, steps


def run_tesseract(image_array):
    """OCR one image. Returns (lines, average_confidence).
    Each line = {"text": ..., "confidence": ...}."""
    data = pytesseract.image_to_data(image_array, config="--oem 3 --psm 4",
                                     output_type=pytesseract.Output.DICT)
    grouped = {}
    for i, word in enumerate(data["text"]):
        word = str(word).strip()
        confidence = float(data["conf"][i])
        if not word or confidence < 0:
            continue
        key = (data["block_num"][i], data["par_num"][i], data["line_num"][i])
        grouped.setdefault(key, []).append((data["left"][i], word, confidence))
    lines = []
    for key in sorted(grouped):
        words = sorted(grouped[key])
        lines.append({"text": " ".join(w for _, w, _ in words),
                      "confidence": round(sum(c for _, _, c in words) / len(words), 1)})
    all_conf = [line["confidence"] for line in lines]
    return lines, (round(sum(all_conf) / len(all_conf), 1) if all_conf else 0.0)


# Letters that OCR often confuses with digits. Only applied INSIDE price-like
# tokens (e.g. "4.2O" -> "4.20"), never to words, and every change is logged.
OCR_DIGIT_FIXES = {"O": "0", "o": "0", "D": "0", "Q": "0", "l": "1", "I": "1", "|": "1",
                   "S": "5", "s": "5", "B": "8", "Z": "2", "z": "2"}
PRICE_LIKE = re.compile(r"(?<![A-Za-z0-9])(-?\$?[0-9OoDQlI|SsBZz]{1,4}\s?[.,]\s?[0-9OoDQlI|SsBZz]{2}-?)(?![A-Za-z0-9])")
TOTAL_KEYWORDS = {"subtotal": r"SUB\s*-?\s*TOTAL", "tax": r"\bTAX\b",
                  "total": r"(?<!SUB)(?<!SUB )\bTOTAL\b|BALANCE DUE|AMOUNT DUE"}


def clean_ocr_text(raw_lines):
    """Python OCR cleanup. Returns a dict with the cleaned text, a log of every
    change, and the likely prices. The raw text is kept separately."""
    changes, cleaned_lines, likely_prices = [], [], []
    for number, line in enumerate(raw_lines, start=1):
        text = re.sub(r"\s+", " ", line["text"]).strip()
        if not text:
            continue

        def fix_token(match):
            token = match.group(1)
            if not re.search(r"\d", token):          # needs at least one real digit
                return token
            fixed = re.sub(r"\s", "", token)
            fixed = "".join(OCR_DIGIT_FIXES.get(ch, ch) for ch in fixed)
            if re.fullmatch(r"-?\$?\d+,\d{2}-?", fixed):
                fixed = fixed.replace(",", ".")
            if fixed != token:
                changes.append({"line": number, "before": token, "after": fixed,
                                "uncertain": any(ch in OCR_DIGIT_FIXES for ch in token)})
            return fixed

        text = PRICE_LIKE.sub(fix_token, text)
        cleaned_lines.append(text)
        price_match = re.search(r"(-?\$?\d+\.\d{2}-?)\s*$", text)
        if price_match:
            kind = "item?"
            upper = text.upper()
            for label, pattern in TOTAL_KEYWORDS.items():
                if re.search(pattern, upper):
                    kind = label
                    break
            likely_prices.append({"line": number, "value": money_str(to_money(price_match.group(1))),
                                  "kind": kind, "text": text,
                                  "corrected": any(c["line"] == number for c in changes)})
    return {"clean_text": "\n".join(cleaned_lines), "changes": changes, "likely_prices": likely_prices}


def run_reader_a(image_path, model, tesseract_path):
    """READER A. Returns a result dict; never raises (errors are reported)."""
    started = time.time()
    result = {"ok": False, "error": None, "model": model, "seconds": 0, "fields": None,
              "raw_response": "", "ocr": None}
    try:
        if pytesseract is None:
            raise RuntimeError("pytesseract is not installed (pip install pytesseract)")
        if not tesseract_path:
            raise RuntimeError("Tesseract OCR was not found. Install it (UB Mannheim build) "
                               "or set its path in Settings.")
        pytesseract.pytesseract.tesseract_cmd = tesseract_path

        # Step 1-2: preprocess + OCR (try two versions, keep the clearer one)
        images, steps = preprocess_for_ocr(image_path)
        best = None
        for version, picture in images.items():
            lines, average = run_tesseract(picture)
            score = sum(1 for line in lines if line["confidence"] >= 60)
            if best is None or score > best[0]:
                best = (score, version, lines, average)
        _, version, lines, average = best
        steps.append(f"OCR used the '{version}' version (average confidence {average:.0f}%)")
        raw_text = "\n".join(line["text"] for line in lines)
        low_confidence = [line["text"] for line in lines if line["confidence"] < 50]

        # Step 3: Python cleanup
        cleanup = clean_ocr_text(lines)
        result["ocr"] = {"raw_text": raw_text, "clean_text": cleanup["clean_text"],
                         "changes": cleanup["changes"], "likely_prices": cleanup["likely_prices"],
                         "average_confidence": average, "line_count": len(lines),
                         "low_confidence_lines": low_confidence, "preprocess_steps": steps}
        if not raw_text.strip():
            raise RuntimeError("OCR found no text on this photo (too blurry or dark?)")

        # Step 4-5: Gemma 4 organizes the cleaned text (text only, no image)
        price_hints = "\n".join(f"line {p['line']}: {p['value']} ({p['kind']})"
                                + ("  [OCR-corrected, uncertain]" if p["corrected"] else "")
                                for p in cleanup["likely_prices"])
        prompt = ("You are Reader A of a receipt checking app. Below is OCR text from a photographed paper "
                  "receipt. OCR may contain mistakes; do not repair numbers yourself.\n\n"
                  f"=== OCR TEXT ===\n{cleanup['clean_text']}\n=== END OCR TEXT ===\n\n"
                  f"Prices Python spotted at the end of lines:\n{price_hints or '(none)'}\n\n"
                  f"{EXTRACTION_RULES}")
        answer = ask_gemma(prompt, model, schema=RECEIPT_SCHEMA)
        result["raw_response"] = answer
        result["fields"] = normalize_reader_output(parse_json_answer(answer))
        result["ok"] = True
    except Exception as error:      # report any problem instead of crashing the app
        result["error"] = str(error)
    result["seconds"] = round(time.time() - started, 1)
    return result


# =====================================================================
# SECTION 7 - READER B:  GEMMA 4 VISION LOOKS AT THE ORIGINAL PHOTO
# =====================================================================
def run_reader_b(image_path, model):
    """READER B. Gets ONLY the photo + instructions - never Reader A's text or
    fields - in its own separate request."""
    started = time.time()
    result = {"ok": False, "error": None, "model": model, "seconds": 0, "fields": None, "raw_response": ""}
    try:
        prompt = ("You are Reader B of a receipt checking app. Look carefully at this photo of a paper "
                  "receipt and read it yourself.\n\n" + EXTRACTION_RULES)
        answer = ask_gemma(prompt, model, image_path=image_path, schema=RECEIPT_SCHEMA)
        result["raw_response"] = answer
        result["fields"] = normalize_reader_output(parse_json_answer(answer))
        result["ok"] = True
    except Exception as error:
        result["error"] = str(error)
    result["seconds"] = round(time.time() - started, 1)
    return result


# =====================================================================
# SECTION 8 - PYTHON VERIFICATION ENGINE
# =====================================================================
# Test errors for Demo 3. They are applied to COPIES of the readings while
# verifying - the original readings are never changed.
TEST_ERRORS = {
    "a_subtotal": "Reader A misreads the subtotal (-$0.60)",
    "b_item": "Reader B misreads the first item price (+$1.00)",
    "both_total": "Both readers misread the total (-$0.10)",
    "both_tax_missing": "Both readers miss the tax line",
    "unresolvable": "Readers disagree on the total AND tax is missing",
}

SOURCE_A, SOURCE_B = "Reader A", "Reader B"
SOURCE_OCR, SOURCE_SUM = "printed in OCR text", "sum of items"
SOURCE_FOLLOWUP, SOURCE_USER = "Gemma follow-up", "You"
EXCLUDED = "EXCLUDED"   # marker: "this item is not really on the receipt"


def shift_money(text, change):
    value = to_money(text)
    return money_str(value + Decimal(change)) if value is not None else text


def apply_test_errors(fields, which, errors):
    """Change a COPY of one reader's fields to simulate a misread."""
    if "a_subtotal" in errors and which == "a":
        fields["subtotal"] = shift_money(fields["subtotal"], "-0.60")
    if "b_item" in errors and which == "b" and fields["items"]:
        fields["items"][0]["price"] = shift_money(fields["items"][0]["price"], "1.00")
    if "both_total" in errors:
        fields["total"] = shift_money(fields["total"], "-0.10")
    if "both_tax_missing" in errors:
        fields["tax"] = ""
    if "unresolvable" in errors:
        fields["tax"] = ""
        fields["total"] = shift_money(fields["total"], "1.00" if which == "a" else "-1.00")
    return fields


def reader_fields(record, which):
    reader = record.get(f"reader_{which}") or {}
    if not reader.get("ok") or not reader.get("fields"):
        return None
    fields = json.loads(json.dumps(reader["fields"]))       # deep copy
    return apply_test_errors(fields, which, record.get("injected_errors", []))


def followup_answers(record, field, item_key=None):
    """Values Gemma gave in follow-up answers for one field."""
    return [f for f in record.get("followups", [])
            if f["field"] == field and f.get("item_key") == item_key and f.get("readable")]


def weight(sources):
    """How much evidence supports a value. You (the user) always win."""
    return sum(100 if s == SOURCE_USER else 1 for s in sources)


def match_items(items_a, items_b):
    """Pair up the item lists of the two readers by name and price."""
    candidates = []
    for i, item_a in enumerate(items_a):
        for j, item_b in enumerate(items_b):
            similarity = name_similarity(item_a["name"], item_b["name"])
            same_price = item_a["price"] != "" and item_a["price"] == item_b["price"]
            if similarity >= 0.45 or (same_price and similarity >= 0.2):
                candidates.append((similarity + (0.5 if same_price else 0), i, j))
    pairs, used_a, used_b = [], set(), set()
    for _, i, j in sorted(candidates, reverse=True):
        if i not in used_a and j not in used_b:
            used_a.add(i)
            used_b.add(j)
            pairs.append((i, j))
    pairs += [(i, None) for i in range(len(items_a)) if i not in used_a]
    pairs += [(None, j) for j in range(len(items_b)) if j not in used_b]
    pairs.sort(key=lambda p: p[0] if p[0] is not None else p[1] + 0.5)
    return pairs


def resolve_items(record, fields_a, fields_b, subtotal_targets, ocr_values):
    """Decide every item's price. Disagreements are settled by arithmetic:
    the combination of prices that adds up to a subtotal a reader saw wins."""
    items_a = fields_a["items"] if fields_a else []
    items_b = fields_b["items"] if fields_b else []
    both_readers = fields_a is not None and fields_b is not None
    pairs = []
    for i, j in match_items(items_a, items_b):
        item_a = items_a[i] if i is not None else None
        item_b = items_b[j] if j is not None else None
        key = f"{i}-{j}"
        options = {}                         # price -> list of sources
        for source, item in ((SOURCE_A, item_a), (SOURCE_B, item_b)):
            if item is not None:
                options.setdefault(to_money(item["price"]), []).append(source)
        if both_readers and (item_a is None or item_b is None):
            other = SOURCE_B if item_a is not None else SOURCE_A
            options[EXCLUDED] = [f"{other} did not list it"]
        for answer in followup_answers(record, "item", key):
            options.setdefault(to_money(answer["value"]), []).append(SOURCE_FOLLOWUP)
        for price in list(options):
            if price not in (None, EXCLUDED) and abs(price) in ocr_values:
                options[price].append(SOURCE_OCR)
        options.pop(None, None) if len(options) > 1 else None
        pairs.append({"key": key, "a": item_a, "b": item_b, "options": options,
                      "name": (item_b or item_a)["name"]})

    # Try every combination of the uncertain prices (small lists only).
    uncertain = [p for p in pairs if len(p["options"]) > 1]
    chosen_by_math = None
    if uncertain and len(uncertain) <= 10 and subtotal_targets:
        fixed_sum = Decimal("0.00")
        fixed_ok = True
        for pair in pairs:
            if len(pair["options"]) == 1:
                only = next(iter(pair["options"]))
                if only is None:
                    fixed_ok = False
                elif only != EXCLUDED:
                    fixed_sum += only
        matches = []
        if fixed_ok:
            for combo in itertools.product(*[list(p["options"].items()) for p in uncertain]):
                total = fixed_sum + sum((price for price, _ in combo if price != EXCLUDED), Decimal("0.00"))
                if total in subtotal_targets:
                    matches.append((sum(weight(s) for _, s in combo), combo))
        if matches:
            best = max(score for score, _ in matches)
            best_combos = {tuple(price for price, _ in combo) for score, combo in matches if score == best}
            if len(best_combos) == 1:
                chosen_by_math = dict(zip([p["key"] for p in uncertain], best_combos.pop()))

    final_items, repairs, issues = [], [], []
    for pair in pairs:
        options = pair["options"]
        a_price = to_money(pair["a"]["price"]) if pair["a"] else None
        b_price = to_money(pair["b"]["price"]) if pair["b"] else None
        entry = {"key": pair["key"], "name": pair["name"], "a_name": pair["a"]["name"] if pair["a"] else "",
                 "b_name": pair["b"]["name"] if pair["b"] else "", "a_price": money_str(a_price),
                 "b_price": money_str(b_price), "price": None, "status": "verified", "how": ""}
        if len(options) == 1:
            price, sources = next(iter(options.items()))
            entry["price"] = price
            if price is None:
                entry["status"], entry["how"] = "error", "no reader could read this price"
            elif SOURCE_A in sources and SOURCE_B in sources:
                entry["how"] = "both readers agree"
            else:
                entry["status"], entry["how"] = "review", f"only {sources[0]} read this (no second reader)"
        elif chosen_by_math and pair["key"] in chosen_by_math:
            price = chosen_by_math[pair["key"]]
            if price == EXCLUDED:
                repairs.append(f"Removed '{pair['name']}' (seen by only one reader): the subtotal only adds "
                               "up without it.")
                continue
            entry["price"], entry["status"] = price, "repaired"
            entry["how"] = f"readers disagreed; {money_text(price)} is the price that makes the items add up " \
                           "to the subtotal"
            repairs.append(f"Item '{pair['name']}': chose {money_text(price)} "
                           f"(A: {money_text(a_price)}, B: {money_text(b_price)}) because only that makes the "
                           "items add up to the subtotal.")
        else:
            ranked = sorted(options.items(), key=lambda kv: weight(kv[1]), reverse=True)
            top_weight = weight(ranked[0][1])
            leaders = [price for price, sources in ranked if weight(sources) == top_weight]
            if len(leaders) == 1 and leaders[0] != EXCLUDED:
                entry["price"], entry["status"] = leaders[0], "review"
                entry["how"] = "readers disagreed; picked the value with more evidence " \
                               f"({', '.join(ranked[0][1])}) but the math can't confirm it"
            elif len(leaders) == 1 and leaders[0] == EXCLUDED:
                repairs.append(f"Left out '{pair['name']}' - it has less evidence than leaving it out.")
                issues.append({"key": f"item_excluded:{pair['key']}", "severity": "review", "field": "items",
                               "message": f"'{pair['name']}' was left out (seen by one reader only). "
                                          "Add it back in Corrections if it is on the receipt."})
                continue
            elif EXCLUDED in options and len(options) == 2:
                entry["price"] = next(p for p in options if p != EXCLUDED)
                entry["status"], entry["how"] = "review", "only one reader saw this item"
            else:
                entry["status"], entry["how"] = "error", "readers disagree and the math can't decide"
        final_items.append(entry)
    return final_items, repairs, issues


def money_options(record, field, fields_a, fields_b, ocr_values, item_sum):
    """All the values seen for one money field, with the evidence for each."""
    override = record.get("user_overrides", {}).get(field)
    if override not in (None, ""):
        return {to_money(override): [SOURCE_USER]}
    options = {}
    for source, fields in ((SOURCE_A, fields_a), (SOURCE_B, fields_b)):
        if fields:
            value = to_money(fields.get(field))
            if value is not None:
                options.setdefault(value, []).append(source)
    for answer in followup_answers(record, field):
        value = to_money(answer["value"])
        if value is not None:
            options.setdefault(value, []).append(SOURCE_FOLLOWUP)
    if field == "subtotal" and item_sum is not None:
        options.setdefault(item_sum, []).append(SOURCE_SUM)
    for value in options:
        if abs(value) in ocr_values:
            options[value].append(SOURCE_OCR)
    return options


def resolve_money(options, ocr_values):
    """Choose subtotal, tax and total so that subtotal + tax = total.
    Step 1: use values the readers actually saw, if a consistent set exists.
    Step 2: otherwise calculate ONE field from the other two (marked as repaired).
    Step 3: otherwise leave unresolved for a follow-up question / the user."""
    fields = ("subtotal", "tax", "total")
    result = {f: {"value": None, "status": "error", "how": ""} for f in fields}
    repairs = []

    def reader_agreed(sources):
        return SOURCE_A in sources and SOURCE_B in sources

    # ---- Step 1: consistent combinations of values that were read ----
    combos = []
    for s, t, total in itertools.product(options["subtotal"], options["tax"], options["total"]):
        if (s + t).quantize(CENT) == total:
            combos.append((weight(options["subtotal"][s]) + weight(options["tax"][t]) +
                           weight(options["total"][total]), (s, t, total)))
    if combos:
        best = max(score for score, _ in combos)
        winners = {combo for score, combo in combos if score == best}
        if len(winners) == 1:
            for field, value in zip(fields, winners.pop()):
                sources = options[field][value]
                entry = result[field]
                entry["value"] = value
                if SOURCE_USER in sources:
                    entry["status"], entry["how"] = "user", "entered by you"
                elif len(options[field]) > 1:
                    others = [money_text(v) for v in options[field] if v != value]
                    entry["status"] = "repaired"
                    entry["how"] = f"readers disagreed ({', '.join(others)} also seen); only " \
                                   f"{money_text(value)} makes subtotal + tax = total"
                    repairs.append(f"{field.title()}: chose {money_text(value)} over {', '.join(others)} "
                                   "because only it makes subtotal + tax = total.")
                    stronger = [v for v in options[field] if v != value and reader_agreed(options[field][v])]
                    if stronger and abs(value) not in ocr_values:
                        entry["status"] = "review"
                        entry["how"] += " - but both readers saw a different value, please confirm"
                elif reader_agreed(sources):
                    entry["status"], entry["how"] = "verified", "both readers agree; math checks out"
                else:
                    entry["status"] = "verified"
                    entry["how"] = f"read by {', '.join(sources)}; confirmed by subtotal + tax = total"
            return result, repairs, True
        for field in fields:       # several combinations fit equally well
            values = {combo[fields.index(field)] for combo in winners}
            if len(values) > 1:
                result[field]["how"] = "several values fit the math equally well: " + \
                                       ", ".join(money_text(v) for v in sorted(values))
                result[field]["candidates"] = sorted(values)
            else:
                value = values.pop()
                result[field].update(value=value, status="review", how="part of an ambiguous combination")
        return result, repairs, False

    # ---- Step 2: calculate one field from the other two ----
    priority = {"total": 0.3, "tax": 0.2, "subtotal": 0.1}   # tie-break: a total is easiest to misread
    attempts = []
    for calc_field in fields:
        others = [f for f in fields if f != calc_field]
        if any(SOURCE_USER in s for s in options[calc_field].values()):
            continue        # never overwrite a value you typed in
        for first, second in itertools.product(options[others[0]], options[others[1]]):
            known = dict(zip(others, (first, second)))
            user_involved = any(SOURCE_USER in options[o][known[o]] for o in others)
            if user_involved and options[calc_field]:
                continue    # don't change a reading just to fit your value - show the math error instead
            if calc_field == "total":
                value = known["subtotal"] + known["tax"]
            elif calc_field == "tax":
                value = known["total"] - known["subtotal"]
            else:
                value = known["total"] - known["tax"]
            value = value.quantize(CENT)
            subtotal = known.get("subtotal", value if calc_field == "subtotal" else None)
            tax = known.get("tax", value if calc_field == "tax" else None)
            if subtotal is None or subtotal <= 0 or tax < 0 or tax > subtotal * MAX_TAX_RATE:
                continue        # impossible receipt - don't use it
            score = weight(options[others[0]][first]) + weight(options[others[1]][second]) + \
                    (1 if value in ocr_values else 0) + priority[calc_field]
            strong = all(weight(options[o][known[o]]) >= 2 for o in others)
            attempts.append((score, calc_field, value, known, strong))
    if attempts:
        attempts.sort(key=lambda a: a[0], reverse=True)
        top = attempts[0]
        tie = [a for a in attempts if abs(a[0] - top[0]) < 1e-9 and (a[1], a[2]) != (top[1], top[2])]
        if not tie:
            _, calc_field, value, known, strong = top
            for field, known_value in known.items():
                sources = options[field][known_value]
                result[field]["value"] = known_value
                if SOURCE_USER in sources:
                    result[field].update(status="user", how="entered by you")
                elif reader_agreed(sources) or (len(options[field]) == 1 and weight(sources) >= 2):
                    result[field].update(status="verified", how=f"seen by {', '.join(sources)}")
                elif weight(sources) >= 2:
                    result[field].update(status="repaired", how=f"readers disagreed; settled by "
                                                                f"{', '.join(sources)}")
                    repairs.append(f"{field.title()}: chose {money_text(known_value)} "
                                   f"({', '.join(sources)}) over the readers' other values.")
                else:
                    result[field].update(status="review", how=f"only seen by {', '.join(sources)}")
            entry = result[calc_field]
            entry["value"] = value
            formula = {"total": "subtotal + tax", "tax": "total - subtotal", "subtotal": "total - tax"}[calc_field]
            if not options[calc_field]:
                entry["status"] = "calculated"
                entry["how"] = f"not readable on the receipt; calculated as {formula} = {money_text(value)}"
                repairs.append(f"{calc_field.title()}: no reader could read it, so Python calculated "
                               f"{formula} = {money_text(value)}. (Calculated, not read.)")
            else:
                seen = ", ".join(money_text(v) for v in options[calc_field])
                entry["status"] = "repaired"
                entry["how"] = f"readers saw {seen}, which breaks the math; {formula} = {money_text(value)}"
                repairs.append(f"{calc_field.title()}: readers saw {seen}, but subtotal + tax = total "
                               f"requires {money_text(value)}. Replaced (originals kept).")
                agreed = any(reader_agreed(s) for s in options[calc_field].values())
                if agreed and value not in ocr_values:
                    entry["status"] = "review"
                    entry["how"] += " - both readers agreed on the old value, please confirm"
            if not strong:
                entry["status"] = "review"
                entry["how"] += " (based on single-reader values)"
            return result, repairs, True

    # ---- Step 3: can't decide ----
    for field in fields:
        values = list(options[field])
        if len(values) == 1:
            sources = options[field][values[0]]
            if SOURCE_USER in sources:
                result[field].update(value=values[0], status="user", how="entered by you")
            elif reader_agreed(sources):
                result[field].update(value=values[0], status="verified",
                                     how="both readers agree (see the subtotal + tax = total check)")
            else:
                result[field].update(value=values[0], status="review",
                                     how=f"seen by {', '.join(sources)}, but the math can't be checked")
        elif len(values) > 1:
            result[field]["how"] = "readers disagree: " + ", ".join(money_text(v) for v in values)
            result[field]["candidates"] = values
        else:
            result[field]["how"] = "no reader could read it"
    return result, repairs, False


def resolve_text_field(record, field, fields_a, fields_b, ocr_text):
    """Store name / date. Returns (value, status, how, candidates)."""
    override = record.get("user_overrides", {}).get(field)
    if override:
        return override, "user", "entered by you", []
    value_a = (fields_a or {}).get(field, "")
    value_b = (fields_b or {}).get(field, "")
    answers = [a["value"] for a in followup_answers(record, field)]
    if field == "date":
        printed = {d.isoformat() for d in dates_in_text(ocr_text)}
        answers = [parse_receipt_date(a).isoformat() for a in answers if parse_receipt_date(a)]
        if value_a and value_a == value_b:
            return value_a, "verified", "both readers agree", []
        for answer in answers:
            return answer, "repaired", "settled by the Gemma follow-up answer", []
        in_ocr = [v for v in (value_a, value_b) if v and v in printed]
        if value_a and value_b and len(set(in_ocr)) == 1:
            return in_ocr[0], "repaired", "readers disagreed; this date is the one printed in the OCR text", []
        if value_a and value_b:
            return "", "error", "readers disagree", [value_a, value_b]
        single = value_a or value_b
        if single:
            source = SOURCE_A if value_a else SOURCE_B
            return single, "review", f"only {source} read the date", []
        return "", "error", "no reader could read the date", []
    # store name
    if value_a and value_b and name_similarity(value_a, value_b) >= 0.75:
        upper_ocr = (ocr_text or "").upper()
        best = value_a if value_a.upper() in upper_ocr and value_b.upper() not in upper_ocr else value_b
        return best, "verified", "both readers agree", []
    if answers:
        return answers[0], "repaired", "settled by the Gemma follow-up answer", []
    if value_a and value_b:
        return value_b, "review", f"readers disagree ('{value_a}' vs '{value_b}')", [value_a, value_b]
    if value_a or value_b:
        return value_a or value_b, "review", "only one reader read the store name", []
    return "", "error", "no reader could read the store name", []


def verify_receipt(record):
    """THE VERIFICATION ENGINE. Runs all five checks, makes provable repairs and
    lists what still needs Gemma or you. Pure Python - no AI involved."""
    fields_a, fields_b = reader_fields(record, "a"), reader_fields(record, "b")
    reader_a = record.get("reader_a") or {}
    ocr = reader_a.get("ocr") or {}
    ocr_text = (ocr.get("raw_text", "") + "\n" + ocr.get("clean_text", "")).strip()
    ocr_values = money_values_in_text(ocr_text)
    overrides = record.get("user_overrides", {})
    issues, repairs, checks = [], [], []
    verification = {"time": datetime.now().isoformat(timespec="seconds"), "fields": {}, "items": [],
                    "issues": issues, "repairs": repairs, "checks": checks, "questions": [],
                    "item_sum": "", "overall": "error"}

    if fields_a is None and fields_b is None:
        issues.append({"key": "no_readers", "severity": "error", "field": "all",
                       "message": "Neither reader produced a result. Run the readers first."})
        checks.append({"name": "Readers", "status": "error", "details": ["No reader results yet."]})
        return verification
    if fields_a is None or fields_b is None:
        missing = "Reader A" if fields_a is None else "Reader B"
        issues.append({"key": "one_reader", "severity": "review", "field": "all",
                       "message": f"{missing} has no result, so nothing can be cross-checked. "
                                  "Re-run it, or confirm the values yourself."})

    # ---- Items ----
    subtotal_targets = set()
    for source in (fields_a, fields_b):
        if source and to_money(source.get("subtotal")) is not None:
            subtotal_targets.add(to_money(source["subtotal"]))
    for answer in followup_answers(record, "subtotal"):
        if to_money(answer["value"]) is not None:
            subtotal_targets.add(to_money(answer["value"]))
    if overrides.get("subtotal"):
        subtotal_targets = {to_money(overrides["subtotal"])}

    if overrides.get("items") is not None:
        items = [{"key": f"user-{i}", "name": it["name"], "a_name": "", "b_name": "", "a_price": "",
                  "b_price": "", "price": to_money(it["price"]), "status": "user", "how": "entered by you"}
                 for i, it in enumerate(overrides["items"])]
    else:
        items, item_repairs, item_issues = resolve_items(record, fields_a, fields_b, subtotal_targets, ocr_values)
        repairs.extend(item_repairs)
        issues.extend(item_issues)
    known_prices = [it["price"] for it in items if it["price"] is not None]
    item_sum = sum(known_prices, Decimal("0.00")) if items and len(known_prices) == len(items) else None
    verification["item_sum"] = money_str(item_sum)

    # ---- Money fields ----
    options = {f: money_options(record, f, fields_a, fields_b, ocr_values, item_sum)
               for f in ("subtotal", "tax", "total")}
    money, money_repairs, math_ok = resolve_money(options, ocr_values)
    repairs.extend(money_repairs)

    # ---- Store, date, category ----
    store = resolve_text_field(record, "store", fields_a, fields_b, ocr_text)
    receipt_date = resolve_text_field(record, "date", fields_a, fields_b, ocr_text)
    category_a, category_b = (fields_a or {}).get("category", ""), (fields_b or {}).get("category", "")
    if overrides.get("category"):
        category = (overrides["category"], "user", "chosen by you")
    elif category_a and category_a == category_b:
        category = (category_a, "verified", "both readers agree")
    else:
        category = (category_b or category_a or "Other", "info",
                    f"readers suggested '{category_a}' and '{category_b}' - change it below if needed")

    def field_entry(value, status, how, a_value, b_value, candidates=None):
        return {"value": value, "status": status, "how": how, "a": a_value, "b": b_value,
                "candidates": [str(c) for c in (candidates or [])]}

    verification["fields"] = {
        "store": field_entry(store[0], store[1], store[2], (fields_a or {}).get("store", ""),
                             (fields_b or {}).get("store", ""), store[3]),
        "date": field_entry(receipt_date[0], receipt_date[1], receipt_date[2], (fields_a or {}).get("date", ""),
                            (fields_b or {}).get("date", ""), receipt_date[3]),
        "category": field_entry(category[0], category[1], category[2], category_a, category_b),
    }
    for field in ("subtotal", "tax", "total"):
        entry = money[field]
        verification["fields"][field] = field_entry(
            money_str(entry["value"]), entry["status"], entry["how"],
            (fields_a or {}).get(field, ""), (fields_b or {}).get(field, ""),
            [money_str(c) for c in entry.get("candidates", [])])

    # ---- CHECK 1: reader agreement ----
    details, disagreements = [], 0
    if fields_a and fields_b:
        for field in ("store", "date", "category", "subtotal", "tax", "total"):
            a_value, b_value = fields_a.get(field, ""), fields_b.get(field, "")
            same = (name_similarity(a_value, b_value) >= 0.75) if field == "store" else (a_value == b_value)
            if not same:
                disagreements += 1
            details.append(f"{field:<9} A: {a_value or '—':<18} B: {b_value or '—':<18} "
                           f"{'agree' if same else 'DIFFERENT'}")
        item_pairs_same = sum(1 for it in items if it["a_price"] and it["a_price"] == it["b_price"])
        details.append(f"items     A: {len(fields_a['items'])} lines, B: {len(fields_b['items'])} lines, "
                       f"{item_pairs_same} prices identical")
        if item_pairs_same < max(len(fields_a["items"]), len(fields_b["items"])):
            disagreements += 1
        status = "pass" if disagreements == 0 else "review"
    else:
        details.append("Only one reader result - agreement can't be checked.")
        status = "review"
    checks.append({"name": "1. Reader agreement", "status": status, "details": details})

    # ---- CHECK 2: item arithmetic ----
    subtotal_value = money["subtotal"]["value"]
    if item_sum is None:
        checks.append({"name": "2. Items add up to subtotal", "status": "error",
                       "details": ["Some item prices are missing, so the items can't be added."]})
    elif subtotal_value is None:
        checks.append({"name": "2. Items add up to subtotal", "status": "error",
                       "details": [f"Items add up to {money_text(item_sum)} but the subtotal is unknown."]})
    elif item_sum == subtotal_value:
        checks.append({"name": "2. Items add up to subtotal", "status": "pass",
                       "details": [f"{len(items)} items add up to {money_text(item_sum)} = subtotal ✓"]})
    else:
        checks.append({"name": "2. Items add up to subtotal", "status": "review",
                       "details": [f"Items add up to {money_text(item_sum)} but the subtotal is "
                                   f"{money_text(subtotal_value)} (difference "
                                   f"{money_text(subtotal_value - item_sum)})."]})
        issues.append({"key": "math:items", "severity": "review", "field": "items",
                       "message": f"Items add up to {money_text(item_sum)}, subtotal is "
                                  f"{money_text(subtotal_value)}. An item or discount may be missing - fix the "
                                  "items in Corrections or confirm."})

    # ---- CHECK 3: subtotal + tax = total ----
    tax_value, total_value = money["tax"]["value"], money["total"]["value"]
    if None in (subtotal_value, tax_value, total_value):
        checks.append({"name": "3. Subtotal + tax = total", "status": "error",
                       "details": ["At least one of subtotal / tax / total is unknown."]})
    elif subtotal_value + tax_value == total_value:
        checks.append({"name": "3. Subtotal + tax = total", "status": "pass",
                       "details": [f"{money_text(subtotal_value)} + {money_text(tax_value)} = "
                                   f"{money_text(total_value)} ✓"]})
    else:
        checks.append({"name": "3. Subtotal + tax = total", "status": "error",
                       "details": [f"{money_text(subtotal_value)} + {money_text(tax_value)} = "
                                   f"{money_text(subtotal_value + tax_value)}, not {money_text(total_value)}"]})
        issues.append({"key": "math:total", "severity": "error", "field": "total",
                       "message": "Subtotal + tax does not equal the total. Correct a value, or tick "
                                  "'values are correct as printed' if the receipt itself is like that."})

    # ---- CHECK 4: printed price verification ----
    details = []
    if not ocr_text:
        details.append("No OCR text available, so prices can't be compared with the printed text.")
        issues.append({"key": "no_ocr", "severity": "review", "field": "items",
                       "message": "Reader A's OCR text is missing, so no price could be checked against the "
                                  "printed text. Look at the photo and confirm the prices."})
        status = "review"
    else:
        not_found = 0
        for index, item in enumerate(items):
            if item["price"] is None:
                continue
            if abs(item["price"]) in ocr_values:
                details.append(f"✓ {item['name']}: {money_text(item['price'])} found in printed text")
            elif item["status"] != "user":
                not_found += 1
                details.append(f"? {item['name']}: {money_text(item['price'])} NOT found in printed text")
                if item["status"] == "verified":
                    item["status"] = "review"
                    item["how"] += "; price not found in the OCR text"
                issues.append({"key": f"ocr_price:{item['key']}", "severity": "review", "field": "items",
                               "message": f"{item['name']} {money_text(item['price'])}: not found in the "
                                          "printed OCR text - check it against the photo."})
        for field in ("subtotal", "tax", "total"):
            value = money[field]["value"]
            if value is not None:
                details.append(f"{'✓' if abs(value) in ocr_values else '·'} {field}: {money_text(value)} "
                               f"{'found' if abs(value) in ocr_values else 'not found'} in printed text")
        status = "pass" if not_found == 0 else "review"
    checks.append({"name": "4. Prices appear on the printed receipt", "status": status, "details": details})

    # ---- CHECK 5: missing or suspicious information ----
    details = []
    seen_items = {}
    for item in items:
        if item["price"] is None:
            details.append(f"Missing price: {item['name']}")
            issues.append({"key": f"item_price:{item['key']}", "severity": "error", "field": "items",
                           "message": f"{item['name']}: {item['how']}.",
                           "candidates": [p for p in (item["a_price"], item["b_price"]) if p]})
        signature = (normalize_name(item["name"]), item["price"])
        if signature in seen_items:
            details.append(f"Possible duplicate: {item['name']} {money_text(item['price'])}")
            issues.append({"key": f"duplicate:{item['key']}", "severity": "review", "field": "items",
                           "message": f"'{item['name']}' appears twice at the same price. Real (bought two) "
                                      "or a double-read?"})
        seen_items[signature] = True
        if item["status"] in ("review", "error") and item["price"] is not None:
            issues.append({"key": f"item:{item['key']}", "severity": item["status"], "field": "items",
                           "message": f"{item['name']} {money_text(item['price'])}: {item['how']}."})
    if not items:
        details.append("No items were found.")
        issues.append({"key": "no_items", "severity": "review", "field": "items",
                       "message": "No purchased items were read. Add them in Corrections or confirm."})
    for field in ("store", "date", "subtotal", "tax", "total"):
        entry = verification["fields"][field]
        if entry["status"] in ("review", "error"):
            issues.append({"key": f"field:{field}", "severity": entry["status"], "field": field,
                           "message": f"{field.title()}: {entry['how']}.", "candidates": entry["candidates"]})
        if entry["status"] == "calculated":
            details.append(f"{field.title()} was calculated, not read.")
    parsed = parse_receipt_date(receipt_date[0]) if receipt_date[0] else None
    problem = date_problem(parsed) if receipt_date[0] else None
    if problem and receipt_date[0]:
        details.append(f"Suspicious date: {problem}")
        issues.append({"key": "date_suspicious", "severity": "error", "field": "date",
                       "message": f"The date {receipt_date[0]} looks wrong ({problem})."})
    if total_value is not None:
        if total_value <= 0:
            details.append("Total is zero or negative.")
            issues.append({"key": "total_nonpositive", "severity": "error", "field": "total",
                           "message": "The total is zero or negative."})
        elif total_value > UNUSUAL_TOTAL:
            details.append(f"Unusually large total ({money_text(total_value)}).")
            issues.append({"key": "total_large", "severity": "review", "field": "total",
                           "message": f"Total {money_text(total_value)} is unusually large - double-check it."})
    if subtotal_value and tax_value is not None and subtotal_value > 0 and tax_value > subtotal_value * MAX_TAX_RATE:
        details.append("Tax is more than 15% of the subtotal.")
        issues.append({"key": "tax_high", "severity": "review", "field": "tax",
                       "message": "Tax is more than 15% of the subtotal - double-check it."})
    if ocr.get("line_count"):
        low = len(ocr.get("low_confidence_lines", []))
        if low / ocr["line_count"] > 0.3:
            details.append(f"OCR struggled with {low} of {ocr['line_count']} lines (blurry or faded areas).")
    for label, fields in (("Reader A", fields_a), ("Reader B", fields_b)):
        if fields and fields.get("notes"):
            details.append(f"{label} note: {fields['notes']}")
        if fields and fields.get("unparseable"):
            details.append(f"{label} wrote values that aren't clear numbers: {'; '.join(fields['unparseable'])}")
    checks.append({"name": "5. Missing or suspicious information",
                   "status": "pass" if not details else ("error" if any(i["severity"] == "error" for i in issues)
                                                         else "review"),
                   "details": details or ["Nothing missing or suspicious."]})

    # ---- Answer key (sample receipts only) ----
    key = load_answer_key().get(record.get("file_name", ""))
    if key:
        compare = [f"{f}: {'✓' if verification['fields'][f]['value'] == key[f] else '✗ expected ' + key[f]}"
                   for f in ("subtotal", "tax", "total", "date")]
        verification["answer_key"] = "Answer key: " + "  ".join(compare)

    # ---- Resolve issues the user already handled ----
    confirmed = set(record.get("confirmed_keys", []))
    for issue in issues:
        issue["resolved"] = False
        if issue["severity"] == "review" and issue["key"] in confirmed:
            issue["resolved"], issue["resolved_how"] = True, "confirmed by you"
        if issue["key"].startswith("math:") and record.get("accept_inconsistent"):
            issue["resolved"], issue["resolved_how"] = True, "you confirmed the receipt is printed this way"
    for field, entry in verification["fields"].items():
        if entry["status"] == "review" and f"field:{field}" in confirmed:
            entry["status"] = "confirmed"
    for item in items:
        if item["status"] == "review" and (f"item:{item['key']}" in confirmed or
                                           f"ocr_price:{item['key']}" in confirmed):
            item["status"] = "confirmed"

    verification["items"] = [dict(it, price=money_str(it["price"])) for it in items]
    verification["questions"] = build_followup_questions(record, verification)
    open_issues = [i for i in issues if not i["resolved"]]
    if any(i["severity"] == "error" for i in open_issues):
        verification["overall"] = "error"
    elif open_issues:
        verification["overall"] = "needs_review"
    else:
        verification["overall"] = "ready"
    return verification


# =====================================================================
# SECTION 9 - GEMMA FOLLOW-UP QUESTIONS
# =====================================================================
FOLLOWUP_SCHEMA = {"type": "object",
                   "properties": {"readable": {"type": "boolean"}, "value_as_printed": {"type": "string"},
                                  "explanation": {"type": "string"}},
                   "required": ["readable", "value_as_printed", "explanation"]}
FIELD_LABELS = {"subtotal": "SUBTOTAL", "tax": "TAX", "total": "TOTAL", "date": "transaction date",
                "store": "store name"}


def build_followup_questions(record, verification):
    """One precise question for each thing Python could not settle."""
    questions = []
    asked = {(f["field"], f.get("item_key")) for f in record.get("followups", [])}
    for field in ("store", "date", "subtotal", "tax", "total"):
        entry = verification["fields"][field]
        if entry["status"] != "error" or record.get("user_overrides", {}).get(field):
            continue
        label = FIELD_LABELS[field]
        if entry["candidates"]:
            shown = [money_text(to_money(c)) if field in ("subtotal", "tax", "total") else c
                     for c in entry["candidates"]]
            text = (f"The receipt image appears to show either {' or '.join(shown)} as the {label}. "
                    f"Please examine the {label} region of the original image and identify the printed value. "
                    "If it is unreadable, report that instead of guessing.")
        else:
            text = (f"No reader could find the {label} on this receipt. Please look for the {label} on the "
                    "original image and report it exactly as printed. If it is unreadable or not printed, "
                    "report that instead of guessing.")
        questions.append({"field": field, "item_key": None, "text": text,
                          "already_asked": (field, None) in asked})
    for item in verification["items"]:
        if item["status"] == "error" and record.get("user_overrides", {}).get("items") is None:
            options = [money_text(to_money(p)) for p in (item["a_price"], item["b_price"]) if p]
            text = (f"Please find the line for '{item['name']}' on the original receipt image. "
                    + (f"It appears to show either {' or '.join(options)}. " if options else "")
                    + "Report the price exactly as printed. If it is unreadable, report that instead of guessing.")
            questions.append({"field": "item", "item_key": item["key"], "text": text,
                              "already_asked": ("item", item["key"]) in asked})
    return questions


def ask_followup_question(question, image_path, model):
    """Ask Gemma (vision) one precise question about the original photo."""
    prompt = (question["text"] + "\n\nAnswer in JSON: readable (true/false), value_as_printed (exactly as "
              "printed, or empty if unreadable), explanation (one short sentence).")
    answer = parse_json_answer(ask_gemma(prompt, model, image_path=image_path, schema=FOLLOWUP_SCHEMA))
    value = str(answer.get("value_as_printed", "")).strip()
    readable = bool(answer.get("readable")) and bool(value)
    if question["field"] in ("subtotal", "tax", "total", "item") and readable and to_money(value) is None:
        readable = False
    return {"field": question["field"], "item_key": question.get("item_key"), "question": question["text"],
            "value": value, "readable": readable, "explanation": str(answer.get("explanation", "")),
            "asked_at": datetime.now().isoformat(timespec="seconds"), "model": model}


# =====================================================================
# SECTION 10 - SAVING VERIFIED RECEIPTS, DUPLICATES, DATA TABLES, EXCEL
# =====================================================================
def build_final_record(verification):
    fields = verification["fields"]
    return {"store": fields["store"]["value"], "date": fields["date"]["value"],
            "category": fields["category"]["value"] or "Other",
            "items": [{"name": it["name"], "price": it["price"], "status": it["status"]}
                      for it in verification["items"]],
            "subtotal": fields["subtotal"]["value"], "tax": fields["tax"]["value"],
            "total": fields["total"]["value"], "repairs": verification["repairs"]}


def find_duplicate(record, receipts):
    """Another verified receipt with the same store, date and total?"""
    final = build_final_record(record["verification"])
    for other in receipts.values():
        if other["id"] == record["id"] or other.get("status") != "verified" or not other.get("final"):
            continue
        same_store = name_similarity(other["final"]["store"], final["store"]) >= 0.8
        if same_store and other["final"]["date"] == final["date"] and other["final"]["total"] == final["total"]:
            return other
    return None


def verified_tables(receipts):
    """Two pandas tables from VERIFIED receipts only. Money is stored in exact cents."""
    receipt_rows, item_rows = [], []
    for record in receipts.values():
        final = record.get("final")
        if record.get("status") != "verified" or not final:
            continue
        receipt_rows.append({"id": record["id"], "date": pd.to_datetime(final["date"]),
                             "store": final["store"], "category": final["category"],
                             "subtotal_cents": to_cents(to_money(final["subtotal"])),
                             "tax_cents": to_cents(to_money(final["tax"])),
                             "total_cents": to_cents(to_money(final["total"])),
                             "item_count": len(final["items"]), "file": record["file_name"]})
        for item in final["items"]:
            item_rows.append({"id": record["id"], "date": pd.to_datetime(final["date"]), "store": final["store"],
                              "category": final["category"], "item": item["name"],
                              "price_cents": to_cents(to_money(item["price"]))})
    receipt_columns = ["id", "date", "store", "category", "subtotal_cents", "tax_cents", "total_cents",
                       "item_count", "file"]
    item_columns = ["id", "date", "store", "category", "item", "price_cents"]
    receipts_df = pd.DataFrame(receipt_rows, columns=receipt_columns)
    items_df = pd.DataFrame(item_rows, columns=item_columns)
    if not receipts_df.empty:
        receipts_df = receipts_df.sort_values("date").reset_index(drop=True)
    return receipts_df, items_df


def export_to_excel(receipts, path):
    """Write the expense tracker: Receipts, Items, Audit trail, Summary + charts."""
    workbook = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="F8B300")
    header_font = Font(bold=True, color="000000")
    money_format = '"$"#,##0.00'

    def write_sheet(sheet, headers, rows, money_columns=(), widths=None):
        sheet.append(headers)
        for cell in sheet[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(vertical="center")
        for row in rows:
            sheet.append(row)
        for column in money_columns:
            for row_cells in sheet.iter_rows(min_row=2, min_col=column, max_col=column):
                row_cells[0].number_format = money_format
        for index, width in enumerate(widths or [], start=1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        sheet.freeze_panes = "A2"

    verified = [r for r in receipts.values() if r.get("status") == "verified" and r.get("final")]
    verified.sort(key=lambda r: r["final"]["date"])

    def as_number(text):       # Decimal -> Excel number (exact to the cent)
        return float(to_money(text)) if to_money(text) is not None else None

    sheet = workbook.active
    sheet.title = "Receipts"
    rows = []
    for record in verified:
        final = record["final"]
        rows.append([record["id"], datetime.fromisoformat(final["date"]).date(), final["store"],
                     final["category"], len(final["items"]), as_number(final["subtotal"]),
                     as_number(final["tax"]), as_number(final["total"]),
                     " | ".join(final.get("repairs", [])) or "none", record["file_name"]])
    write_sheet(sheet, ["Receipt ID", "Date", "Store", "Category", "Items", "Subtotal", "Tax", "Total",
                        "Automatic repairs", "Photo"], rows, (6, 7, 8), [14, 12, 22, 18, 7, 11, 9, 11, 60, 30])
    for cells in sheet.iter_rows(min_row=2, min_col=2, max_col=2):
        cells[0].number_format = "yyyy-mm-dd"
    receipt_count = len(rows)

    item_sheet = workbook.create_sheet("Items")
    item_rows = [[r["id"], datetime.fromisoformat(r["final"]["date"]).date(), r["final"]["store"],
                  r["final"]["category"], item["name"], as_number(item["price"]), item["status"]]
                 for r in verified for item in r["final"]["items"]]
    write_sheet(item_sheet, ["Receipt ID", "Date", "Store", "Category", "Item", "Price", "Check status"],
                item_rows, (6,), [14, 12, 22, 18, 30, 11, 16])
    for cells in item_sheet.iter_rows(min_row=2, min_col=2, max_col=2):
        cells[0].number_format = "yyyy-mm-dd"

    audit_sheet = workbook.create_sheet("Audit trail")
    audit_rows = []
    for record in verified:
        for field, entry in record["verification"]["fields"].items():
            audit_rows.append([record["id"], field, entry["a"], entry["b"], entry["value"],
                               STATUS_STYLE.get(entry["status"], (entry["status"],))[0], entry["how"]])
    write_sheet(audit_sheet, ["Receipt ID", "Field", "Reader A read", "Reader B read", "Final value",
                              "Status", "How it was decided"], audit_rows, (), [14, 10, 18, 18, 18, 20, 80])

    summary = workbook.create_sheet("Summary", 0)
    summary["A1"] = "Ram Ledger - Expense Summary (verified receipts only)"
    summary["A1"].font = Font(bold=True, size=14)
    summary["A2"] = f"Exported {datetime.now():%Y-%m-%d %H:%M}"
    last = receipt_count + 1
    summary["A4"], summary["B4"] = "Total spending", f"=SUM(Receipts!H2:H{max(last, 2)})"
    summary["A5"], summary["B5"] = "Total tax paid", f"=SUM(Receipts!G2:G{max(last, 2)})"
    summary["A6"], summary["B6"] = "Receipts", receipt_count
    summary["A7"], summary["B7"] = "Items purchased", len(item_rows)
    for cell in ("B4", "B5"):
        summary[cell].number_format = money_format
    summary["A9"], summary["B9"] = "Category", "Spending"
    for cell in (summary["A9"], summary["B9"]):
        cell.fill, cell.font = header_fill, header_font
    for offset, category in enumerate(CATEGORIES):
        row = 10 + offset
        summary[f"A{row}"] = category
        summary[f"B{row}"] = f'=SUMIF(Receipts!D2:D{max(last, 2)},A{row},Receipts!H2:H{max(last, 2)})'
        summary[f"B{row}"].number_format = money_format
    category_end = 10 + len(CATEGORIES) - 1

    # Daily totals (Python does the adding, in exact cents)
    daily = {}
    for record in verified:
        daily.setdefault(record["final"]["date"], Decimal("0.00"))
        daily[record["final"]["date"]] += to_money(record["final"]["total"])
    summary["D9"], summary["E9"] = "Date", "Spending"
    for cell in (summary["D9"], summary["E9"]):
        cell.fill, cell.font = header_fill, header_font
    for offset, (day, amount) in enumerate(sorted(daily.items())):
        summary[f"D{10 + offset}"] = datetime.fromisoformat(day).date()
        summary[f"D{10 + offset}"].number_format = "yyyy-mm-dd"
        summary[f"E{10 + offset}"] = float(amount)
        summary[f"E{10 + offset}"].number_format = money_format
    summary.column_dimensions["A"].width = 22
    summary.column_dimensions["B"].width = 14
    summary.column_dimensions["D"].width = 12
    summary.column_dimensions["E"].width = 12

    pie = PieChart()
    pie.title = "Spending by category"
    pie.add_data(Reference(summary, min_col=2, min_row=9, max_row=category_end), titles_from_data=True)
    pie.set_categories(Reference(summary, min_col=1, min_row=10, max_row=category_end))
    pie.height, pie.width = 8, 12
    summary.add_chart(pie, "G2")
    bar = BarChart()
    bar.title = "Spending by category"
    bar.varyColors = True
    bar.legend = None
    bar.add_data(Reference(summary, min_col=2, min_row=9, max_row=category_end), titles_from_data=True)
    bar.set_categories(Reference(summary, min_col=1, min_row=10, max_row=category_end))
    bar.height, bar.width = 8, 12
    summary.add_chart(bar, "G19")
    if daily:
        line = LineChart()
        line.title = "Spending by day"
        line.add_data(Reference(summary, min_col=5, min_row=9, max_row=9 + len(daily)), titles_from_data=True)
        line.set_categories(Reference(summary, min_col=4, min_row=10, max_row=9 + len(daily)))
        line.legend = None
        line.height, line.width = 8, 12
        summary.add_chart(line, "O2")
    workbook.save(path)
    return path


# =====================================================================
# SECTION 11 - SPENDING CHAT  (Gemma understands the question, Python answers)
# =====================================================================
CHAT_INTENTS = ["total_spent", "top_category", "top_store", "top_purchases", "top_items", "busiest_day",
                "receipt_count", "tax_paid", "average_purchase", "category_breakdown", "unsupported"]
CHAT_SCHEMA = {"type": "object", "properties": {
    "intent": {"type": "string", "enum": CHAT_INTENTS},
    "month": {"type": "string"}, "start_date": {"type": "string"}, "end_date": {"type": "string"},
    "store": {"type": "string"}, "category": {"type": "string", "enum": CATEGORIES + [""]},
    "count": {"type": "integer"}},
    "required": ["intent", "month", "start_date", "end_date", "store", "category", "count"]}
CATEGORY_WORDS = {"grocer": "Groceries", "food shop": "Groceries", "dining": "Dining", "restaurant": "Dining",
                  "eating out": "Dining", "coffee": "Dining", "gas": "Transportation/Gas",
                  "fuel": "Transportation/Gas", "transport": "Transportation/Gas", "school": "School Supplies",
                  "supplies": "School Supplies", "book": "School Supplies", "household": "Household",
                  "entertain": "Entertainment", "movie": "Entertainment", "health": "Health/Pharmacy",
                  "pharmacy": "Health/Pharmacy", "medic": "Health/Pharmacy"}
NUMBER_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8,
                "nine": 9, "ten": 10}
MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september",
          "october", "november", "december"]


def interpret_question_with_rules(question, stores):
    """Keyword-based backup for when Gemma isn't available."""
    q = question.lower()
    today = date.today()
    query = {"intent": "unsupported", "month": "", "start_date": "", "end_date": "", "store": "",
             "category": "", "count": 5}
    if "this month" in q:
        query["month"] = today.strftime("%Y-%m")
    elif "last month" in q:
        query["month"] = (today.replace(day=1) - timedelta(days=1)).strftime("%Y-%m")
    elif "this week" in q or "last 7 days" in q:
        query["start_date"], query["end_date"] = (today - timedelta(days=6)).isoformat(), today.isoformat()
    elif "today" in q:
        query["start_date"] = query["end_date"] = today.isoformat()
    for number, name in enumerate(MONTHS, start=1):
        if re.search(rf"\b{name}\b", q):
            year = today.year if number <= today.month else today.year - 1
            query["month"] = f"{year}-{number:02d}"
    for store in sorted(stores, key=len, reverse=True):
        if normalize_name(store) and normalize_name(store) in normalize_name(q):
            query["store"] = store
            break
    for word, category in CATEGORY_WORDS.items():
        if word in q:
            query["category"] = category
            break
    found_number = re.search(r"\b(\d{1,2})\b", q)
    if found_number:
        query["count"] = int(found_number.group(1))
    for word, value in NUMBER_WORDS.items():
        if re.search(rf"\b{word}\b", q):
            query["count"] = value
    if re.search(r"most expensive|biggest|largest|priciest", q):
        query["intent"] = "top_items" if "item" in q else "top_purchases"
    elif "category" in q and re.search(r"most|highest|top|biggest", q):
        query["intent"] = "top_category"
    elif re.search(r"(which|what) (store|shop|place)|store .*most", q):
        query["intent"] = "top_store"
    elif re.search(r"(which|what) day", q):
        query["intent"] = "busiest_day"
    elif "how many" in q:
        query["intent"] = "receipt_count"
    elif "tax" in q:
        query["intent"] = "tax_paid"
    elif "average" in q:
        query["intent"] = "average_purchase"
    elif "breakdown" in q or "by category" in q:
        query["intent"] = "category_breakdown"
    elif re.search(r"how much|spend|spent|total|cost", q):
        query["intent"] = "total_spent"
    return query


def interpret_question_with_gemma(question, stores, model):
    """Gemma only TRANSLATES the question into a query. It never sees amounts."""
    prompt = (f"Today is {date.today().isoformat()}. Translate the user's question about their receipts into a "
              f"query. Do NOT answer it.\nKnown stores: {', '.join(stores) or '(none)'}\n"
              f"Categories: {', '.join(CATEGORIES)}\nIntents: {', '.join(CHAT_INTENTS)}\n"
              "top_purchases = most expensive receipts; top_items = most expensive single items; "
              "busiest_day = the day with the most spending.\n"
              "month: 'YYYY-MM' or ''. start_date/end_date: 'YYYY-MM-DD' or ''. store: a known store or ''. "
              "count: how many results for top lists (default 5).\n"
              f"Question: {question}")
    query = parse_json_answer(ask_gemma(prompt, model, schema=CHAT_SCHEMA))
    # Python double-checks everything Gemma returned
    clean = {"intent": query.get("intent") if query.get("intent") in CHAT_INTENTS else "unsupported",
             "month": query.get("month", "") if re.fullmatch(r"\d{4}-\d{2}", str(query.get("month", ""))) else "",
             "start_date": "", "end_date": "", "store": "", "category": "",
             "count": max(1, min(int(query.get("count") or 5), 50))}
    for key in ("start_date", "end_date"):
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", str(query.get(key, ""))):
            clean[key] = query[key]
    if query.get("category") in CATEGORIES:
        clean["category"] = query["category"]
    if query.get("store"):
        best = max(stores, key=lambda s: name_similarity(s, query["store"]), default="")
        clean["store"] = best if best and name_similarity(best, query["store"]) >= 0.6 else str(query["store"])
    return clean


def describe_filters(query):
    parts = []
    if query["month"]:
        parts.append(datetime.strptime(query["month"], "%Y-%m").strftime("in %B %Y"))
    if query["start_date"] or query["end_date"]:
        parts.append(f"from {query['start_date'] or 'the start'} to {query['end_date'] or 'today'}")
    if query["store"]:
        parts.append(f"at {query['store']}")
    if query["category"]:
        parts.append(f"on {query['category']}")
    return " ".join(parts)


def answer_spending_question(query, receipts_df, items_df):
    """Compute the answer with pandas from verified receipts. Returns text."""
    if receipts_df.empty:
        return "There are no verified receipts yet. Process and save some receipts first."
    data, items = receipts_df.copy(), items_df.copy()

    def apply_filters(frame):
        if query["month"]:
            frame = frame[frame["date"].dt.strftime("%Y-%m") == query["month"]]
        if query["start_date"]:
            frame = frame[frame["date"] >= pd.to_datetime(query["start_date"])]
        if query["end_date"]:
            frame = frame[frame["date"] <= pd.to_datetime(query["end_date"])]
        if query["store"]:
            frame = frame[frame["store"].map(lambda s: name_similarity(s, query["store"]) >= 0.6)]
        if query["category"]:
            frame = frame[frame["category"] == query["category"]]
        return frame

    data, items = apply_filters(data), apply_filters(items)
    where = describe_filters(query)
    w = f" {where}" if where else ""          # e.g. " at Walmart"
    intent = query["intent"]
    if intent == "unsupported":
        return ("I can only answer questions I can compute from your receipts - for example totals, top "
                "categories or stores, most expensive purchases, tax, averages, or your biggest spending day.")
    if data.empty:
        return f"No verified receipts match that{(' (' + where + ')') if where else ''}."
    total = cents_to_money(data["total_cents"].sum())
    if intent == "total_spent":
        return f"You spent {money_text(total)}{w} across {len(data)} receipt(s)."
    if intent == "tax_paid":
        return f"You paid {money_text(cents_to_money(data['tax_cents'].sum()))} in tax{w} ({len(data)} receipts)."
    if intent == "receipt_count":
        return f"You have {len(data)} verified receipt(s){w} with {int(data['item_count'].sum())} items in total."
    if intent == "average_purchase":
        average = (total / len(data)).quantize(CENT, ROUND_HALF_UP)
        return f"Your average receipt{w} is {money_text(average)} ({len(data)} receipts)."
    if intent in ("top_category", "category_breakdown"):
        by_category = data.groupby("category")["total_cents"].sum().sort_values(ascending=False)
        if intent == "top_category":
            name, cents = by_category.index[0], by_category.iloc[0]
            return f"{name} costs you the most{w}: {money_text(cents_to_money(cents))} " \
                   f"({cents / by_category.sum():.0%} of your spending)."
        lines = [f"  {name}: {money_text(cents_to_money(c))}" for name, c in by_category.items()]
        return f"Spending by category{w}:\n" + "\n".join(lines)
    if intent == "top_store":
        by_store = data.groupby("store")["total_cents"].sum().sort_values(ascending=False)
        return f"You spend the most at {by_store.index[0]}: {money_text(cents_to_money(by_store.iloc[0]))}{w}."
    if intent == "busiest_day":
        by_day = data.groupby(data["date"].dt.date)["total_cents"].sum().sort_values(ascending=False)
        return f"Your biggest spending day{w} was {by_day.index[0]:%A, %B %d, %Y}: " \
               f"{money_text(cents_to_money(by_day.iloc[0]))}."
    if intent == "top_purchases":
        top = data.sort_values("total_cents", ascending=False).head(query["count"])
        lines = [f"  {i}. {row.store} on {row.date:%m/%d/%Y}: {money_text(cents_to_money(row.total_cents))}"
                 for i, row in enumerate(top.itertuples(), start=1)]
        return f"Your {len(top)} most expensive purchases{w}:\n" + "\n".join(lines)
    if intent == "top_items":
        if items.empty:
            return "No items match that."
        top = items.sort_values("price_cents", ascending=False).head(query["count"])
        lines = [f"  {i}. {row.item} ({row.store}, {row.date:%m/%d}): {money_text(cents_to_money(row.price_cents))}"
                 for i, row in enumerate(top.itertuples(), start=1)]
        return f"Your {len(top)} most expensive items{w}:\n" + "\n".join(lines)
    return "Sorry, I couldn't work that out."


# =====================================================================
# SECTION 12 - CHARTS  (matplotlib figures shared by Dashboard and Reports)
# =====================================================================
def style_axes(axes, title):
    axes.set_facecolor(SURFACE)
    axes.set_title(title, color=TEXT_PRIMARY, fontsize=11, loc="left", pad=10)
    axes.tick_params(colors=TEXT_SECONDARY, labelsize=8)
    for side in ("top", "right"):
        axes.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        axes.spines[side].set_color("#4a4a48")
    axes.grid(axis="y", color="#333331", linewidth=0.6)
    axes.set_axisbelow(True)


def dollars_formatter(value, _position):
    return f"${value:,.0f}"


def draw_report_charts(figure, receipts_df):
    """Four charts: category, day, running total, tax. Returns hover info."""
    figure.clear()
    figure.set_facecolor(SURFACE)
    hover_targets = []          # (bar_artist, tooltip_text)
    if receipts_df.empty:
        axes = figure.add_subplot(111)
        style_axes(axes, "")
        axes.text(0.5, 0.5, "No verified receipts yet", ha="center", va="center", color=TEXT_SECONDARY,
                  fontsize=13, transform=axes.transAxes)
        axes.set_xticks([])
        axes.set_yticks([])
        return hover_targets
    from matplotlib.ticker import FuncFormatter
    grid = figure.add_gridspec(2, 2, hspace=0.55, wspace=0.28)

    # 1) spending by category (horizontal bars, fixed color per category)
    axes = figure.add_subplot(grid[0, 0])
    style_axes(axes, "Spending by category")
    by_category = receipts_df.groupby("category")["total_cents"].sum().sort_values()
    bars = axes.barh(list(by_category.index), [c / 100 for c in by_category.values], height=0.6,
                     color=[CATEGORY_COLORS.get(c, SERIES_COLOR) for c in by_category.index])
    axes.xaxis.set_major_formatter(FuncFormatter(dollars_formatter))
    axes.grid(axis="y", visible=False)
    axes.grid(axis="x", color="#333331", linewidth=0.6)
    for bar, (name, cents) in zip(bars, by_category.items()):
        hover_targets.append((bar, f"{name}: {money_text(cents_to_money(cents))}"))
        axes.text(bar.get_width(), bar.get_y() + bar.get_height() / 2, f"  {money_text(cents_to_money(cents))}",
                  va="center", color=TEXT_SECONDARY, fontsize=8)
    axes.set_xlim(0, by_category.max() / 100 * 1.3)

    # 2) spending by day
    axes = figure.add_subplot(grid[0, 1])
    style_axes(axes, "Spending by day")
    by_day = receipts_df.groupby(receipts_df["date"].dt.date)["total_cents"].sum()
    labels = [d.strftime("%m/%d") for d in by_day.index]
    bars = axes.bar(labels, [c / 100 for c in by_day.values], color=SERIES_COLOR, width=0.6)
    axes.yaxis.set_major_formatter(FuncFormatter(dollars_formatter))
    axes.tick_params(axis="x", rotation=45)
    for bar, (day, cents) in zip(bars, by_day.items()):
        count = int((receipts_df["date"].dt.date == day).sum())
        hover_targets.append((bar, f"{day:%a %b %d}: {money_text(cents_to_money(cents))} ({count} receipt"
                                   f"{'s' if count != 1 else ''})"))

    # 3) running total over time
    axes = figure.add_subplot(grid[1, 0])
    style_axes(axes, "Total spending over time")
    running = by_day.cumsum()
    axes.plot(range(len(running)), [c / 100 for c in running.values], color=SERIES_COLOR, linewidth=2,
              marker="o", markersize=5)
    axes.set_xticks(range(len(running)))
    axes.set_xticklabels([d.strftime("%m/%d") for d in running.index], rotation=45)
    axes.yaxis.set_major_formatter(FuncFormatter(dollars_formatter))
    axes.annotate(money_text(cents_to_money(running.iloc[-1])), (len(running) - 1, running.iloc[-1] / 100),
                  textcoords="offset points", xytext=(-10, 8), ha="right", color=TEXT_PRIMARY, fontsize=9)

    # 4) tax paid by day
    axes = figure.add_subplot(grid[1, 1])
    style_axes(axes, "Tax paid by day")
    tax_by_day = receipts_df.groupby(receipts_df["date"].dt.date)["tax_cents"].sum()
    bars = axes.bar([d.strftime("%m/%d") for d in tax_by_day.index], [c / 100 for c in tax_by_day.values],
                    color=SERIES_COLOR, width=0.6)
    axes.yaxis.set_major_formatter(FuncFormatter(lambda v, _p: f"${v:,.2f}"))
    axes.tick_params(axis="x", rotation=45)
    for bar, (day, cents) in zip(bars, tax_by_day.items()):
        hover_targets.append((bar, f"Tax on {day:%b %d}: {money_text(cents_to_money(cents))}"))
    return hover_targets


# =====================================================================
# SECTION 13 - THE DESKTOP APPLICATION  (CustomTkinter)
# =====================================================================
def make_app_class():
    """The GUI class is defined inside a function so this file can be imported
    on a computer without tkinter (for testing the engine)."""
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

    class RamLedgerApp(ctk.CTk):
        def __init__(self):
            super().__init__()
            self.title(f"{APP_NAME} - Receipt Reader")
            self.geometry("1440x880")
            self.minsize(1180, 720)

            self.settings = load_settings()
            self.dataset_name = self.settings.get("dataset", "Sample data")
            if self.dataset_name not in DATASETS:
                self.dataset_name = "Sample data"
            self.receipts = load_ledger(DATASETS[self.dataset_name])
            self.current_id = None
            self.busy = False
            self.task_queue = queue.Queue()
            self.preview_images = {}      # keep image references alive
            self.installed_models = []
            self.model = self.settings.get("model", PREFERRED_MODELS[0])
            self.tesseract_path = find_tesseract(self.settings.get("tesseract_path"))

            self.mono = ctk.CTkFont(family="Consolas", size=13)
            self.title_font = ctk.CTkFont(size=22, weight="bold")
            self.header_font = ctk.CTkFont(size=15, weight="bold")

            self.grid_columnconfigure(1, weight=1)
            self.grid_rowconfigure(0, weight=1)
            self.build_sidebar()
            self.pages = {}
            for name, builder in (("Dashboard", self.build_dashboard), ("Import", self.build_import_page),
                                  ("Readers", self.build_readers_page), ("Verification", self.build_verification_page),
                                  ("Reports", self.build_reports_page), ("Chat", self.build_chat_page)):
                frame = ctk.CTkFrame(self, fg_color="transparent")
                builder(frame)
                self.pages[name] = frame
            self.build_status_bar()
            self.refresh_tool_status()
            self.after(100, self.poll_task_queue)
            if self.receipts:
                self.current_id = sorted(self.receipts)[0]
            self.show_page("Dashboard")
            self.protocol("WM_DELETE_WINDOW", self.on_close)

        # ------------------------------------------------------------- layout
        def build_sidebar(self):
            sidebar = ctk.CTkFrame(self, width=210, corner_radius=0, fg_color="#111110")
            sidebar.grid(row=0, column=0, rowspan=2, sticky="nsw")
            sidebar.pack_propagate(False)        # keep the fixed width
            ctk.CTkLabel(sidebar, text="RAM LEDGER", font=ctk.CTkFont(size=24, weight="bold"),
                         text_color=VCU_GOLD).pack(padx=18, pady=(22, 0), anchor="w")
            ctk.CTkLabel(sidebar, text="Richmond student receipts,\nchecked twice.", justify="left",
                         text_color=TEXT_SECONDARY).pack(padx=18, pady=(2, 18), anchor="w")
            self.nav_buttons = {}
            for name, label in (("Dashboard", "Dashboard"), ("Import", "Receipt Import"),
                                ("Readers", "Dual AI Reading"), ("Verification", "Verification Center"),
                                ("Reports", "Expense Reports"), ("Chat", "Spending Chat")):
                button = ctk.CTkButton(sidebar, text=label, anchor="w", height=36, fg_color="transparent",
                                       hover_color="#2a2a28", text_color=TEXT_PRIMARY,
                                       command=lambda n=name: self.show_page(n))
                button.pack(fill="x", padx=10, pady=2)
                self.nav_buttons[name] = button

            ctk.CTkLabel(sidebar, text="Data set", text_color=TEXT_SECONDARY).pack(padx=18, pady=(24, 0), anchor="w")
            self.dataset_menu = ctk.CTkOptionMenu(sidebar, values=list(DATASETS), command=self.change_dataset,
                                                  fg_color="#2a2a28", button_color="#3a3a38")
            self.dataset_menu.set(self.dataset_name)
            self.dataset_menu.pack(fill="x", padx=14, pady=4)
            ctk.CTkLabel(sidebar, text="Gemma 4 model", text_color=TEXT_SECONDARY).pack(padx=18, pady=(10, 0),
                                                                                        anchor="w")
            self.model_menu = ctk.CTkOptionMenu(sidebar, values=[self.model], command=self.change_model,
                                                fg_color="#2a2a28", button_color="#3a3a38")
            self.model_menu.pack(fill="x", padx=14, pady=4)
            self.ollama_label = ctk.CTkLabel(sidebar, text="Ollama: checking…", anchor="w")
            self.ollama_label.pack(fill="x", padx=18, pady=(10, 0))
            self.tesseract_label = ctk.CTkLabel(sidebar, text="Tesseract: checking…", anchor="w")
            self.tesseract_label.pack(fill="x", padx=18)
            ctk.CTkButton(sidebar, text="Re-check tools", height=28, fg_color="#2a2a28", hover_color="#3a3a38",
                          command=self.refresh_tool_status).pack(fill="x", padx=14, pady=(6, 2))
            ctk.CTkButton(sidebar, text="Set Tesseract path…", height=28, fg_color="#2a2a28",
                          hover_color="#3a3a38", command=self.choose_tesseract).pack(fill="x", padx=14, pady=2)
            ctk.CTkLabel(sidebar, text="🔒 100% local: photos never\nleave this laptop.", justify="left",
                         text_color=TEXT_SECONDARY).pack(side="bottom", padx=18, pady=18, anchor="w")

        def build_status_bar(self):
            bar = ctk.CTkFrame(self, height=30, corner_radius=0, fg_color="#111110")
            bar.grid(row=1, column=1, sticky="ew")
            self.status_label = ctk.CTkLabel(bar, text="Ready.", anchor="w", text_color=TEXT_SECONDARY)
            self.status_label.pack(side="left", padx=12)
            self.progress = ctk.CTkProgressBar(bar, width=180, mode="indeterminate", progress_color=VCU_GOLD)
            self.progress.pack(side="right", padx=12)
            self.progress.set(0)

        def show_page(self, name):
            for page in self.pages.values():
                page.grid_forget()
            self.pages[name].grid(row=0, column=1, sticky="nsew", padx=16, pady=(14, 6))
            for button_name, button in self.nav_buttons.items():
                button.configure(fg_color=VCU_GOLD if button_name == name else "transparent",
                                 text_color="#000000" if button_name == name else TEXT_PRIMARY)
            self.current_page = name
            refresh = {"Dashboard": self.refresh_dashboard, "Import": self.refresh_import_page,
                       "Readers": self.refresh_readers_page, "Verification": self.refresh_verification_page,
                       "Reports": self.refresh_reports_page, "Chat": lambda: None}
            refresh[name]()

        def page_header(self, parent, title, subtitle):
            ctk.CTkLabel(parent, text=title, font=self.title_font, text_color=TEXT_PRIMARY).pack(anchor="w")
            ctk.CTkLabel(parent, text=subtitle, text_color=TEXT_SECONDARY).pack(anchor="w", pady=(0, 10))

        def receipt_chooser(self, parent, on_change):
            """A drop-down to pick which receipt the page shows."""
            menu = ctk.CTkOptionMenu(parent, values=["(no receipts)"], width=340, command=on_change,
                                     fg_color="#2a2a28", button_color="#3a3a38")
            return menu

        def receipt_labels(self):
            labels = {}
            for receipt_id, record in sorted(self.receipts.items(), key=lambda kv: kv[1]["file_name"]):
                labels[f"{record['file_name']}  [{record['status']}]"] = receipt_id
            return labels

        def sync_chooser(self, menu):
            labels = self.receipt_labels()
            if not labels:
                menu.configure(values=["(no receipts)"])
                menu.set("(no receipts)")
                return
            menu.configure(values=list(labels))
            for label, receipt_id in labels.items():
                if receipt_id == self.current_id:
                    menu.set(label)
                    return
            first = next(iter(labels))
            menu.set(first)
            self.current_id = labels[first]

        def choose_from_menu(self, label):
            receipt_id = self.receipt_labels().get(label)
            if receipt_id:
                self.current_id = receipt_id
                self.show_page(self.current_page)

        def current_record(self):
            return self.receipts.get(self.current_id) if self.current_id else None

        def dataset_key(self):
            return DATASETS[self.dataset_name]

        def save(self):
            try:
                save_ledger(self.dataset_key(), self.receipts)
            except OSError as error:
                messagebox.showerror(APP_NAME, f"Could not save the ledger:\n{error}")

        def set_status(self, text):
            self.status_label.configure(text=text)

        def image_preview(self, path, max_width, max_height):
            """Open a photo as a CTkImage that fits the given box."""
            try:
                with Image.open(path) as image:
                    image = ImageOps.exif_transpose(image).convert("RGB")
                    image.thumbnail((max_width, max_height))
                    preview = ctk.CTkImage(light_image=image.copy(), dark_image=image.copy(), size=image.size)
                self.preview_images[str(path) + str(max_width)] = preview
                return preview
            except (OSError, ValueError):
                return None

        def write_text(self, textbox, chunks):
            """Fill a textbox. chunks = [(text, color_or_None), ...]"""
            textbox.configure(state="normal")
            textbox.delete("1.0", "end")
            for color in {c for _, c in chunks if c}:
                textbox.tag_config(color, foreground=color)
            for text, color in chunks:
                if color:
                    textbox.insert("end", text, color)
                else:
                    textbox.insert("end", text)
            textbox.configure(state="disabled")

        # ------------------------------------------------- background work
        def run_in_background(self, description, work, on_done):
            """Run slow work (OCR, Gemma) in a thread so the window never freezes.
            work(report) runs in the thread; report(text) updates the status bar.
            on_done(result) runs back in the main window thread."""
            if self.busy:
                messagebox.showinfo(APP_NAME, "Please wait - Ram Ledger is still working on the last task.")
                return
            self.busy = True
            self.set_status(description)
            self.progress.start()

            def report(text):
                self.task_queue.put(("status", text))

            def thread_main():
                try:
                    self.task_queue.put(("done", on_done, work(report), None))
                except Exception as error:
                    self.task_queue.put(("done", on_done, None, error))

            threading.Thread(target=thread_main, daemon=True).start()

        def poll_task_queue(self):
            try:
                while True:
                    message = self.task_queue.get_nowait()
                    if message[0] == "status":
                        self.set_status(message[1])
                    else:
                        _, on_done, result, error = message
                        self.busy = False
                        self.progress.stop()
                        self.progress.set(0)
                        if error:
                            self.set_status(f"Error: {error}")
                            messagebox.showerror(APP_NAME, str(error))
                        else:
                            try:
                                on_done(result)
                            except Exception as done_error:      # keep the app alive
                                self.set_status(f"Error: {done_error}")
                                messagebox.showerror(APP_NAME, f"Something went wrong:\n{done_error}")
            except queue.Empty:
                pass
            self.after(100, self.poll_task_queue)

        # ------------------------------------------------------ sidebar actions
        def refresh_tool_status(self):
            self.installed_models = ollama_installed_models()
            if self.installed_models:
                self.model = choose_default_model(self.installed_models, self.settings.get("model"))
                gemma_models = [m for m in self.installed_models if "gemma" in m] or self.installed_models
                self.model_menu.configure(values=gemma_models)
                self.model_menu.set(self.model)
                self.ollama_label.configure(text="● Ollama running", text_color=STATUS_GREEN)
            else:
                self.ollama_label.configure(text="● Ollama not running", text_color=STATUS_RED)
            self.tesseract_path = find_tesseract(self.settings.get("tesseract_path"))
            if self.tesseract_path and pytesseract:
                self.tesseract_label.configure(text="● Tesseract found", text_color=STATUS_GREEN)
            else:
                self.tesseract_label.configure(text="● Tesseract missing", text_color=STATUS_RED)

        def choose_tesseract(self):
            path = filedialog.askopenfilename(title="Find tesseract.exe",
                                              filetypes=[("Tesseract", "tesseract.exe"), ("All files", "*.*")])
            if path:
                self.settings["tesseract_path"] = path
                save_settings(self.settings)
                self.refresh_tool_status()

        def change_model(self, model):
            self.model = model
            self.settings["model"] = model
            save_settings(self.settings)
            self.set_status(f"Using {model} for both readers.")

        def change_dataset(self, name):
            if self.busy:
                self.dataset_menu.set(self.dataset_name)
                return
            self.dataset_name = name
            self.settings["dataset"] = name
            save_settings(self.settings)
            self.receipts = load_ledger(self.dataset_key())
            self.current_id = sorted(self.receipts)[0] if self.receipts else None
            self.show_page(self.current_page)
            self.set_status(f"Switched to '{name}' ({len(self.receipts)} receipts).")

        # ============================================================ DASHBOARD
        def build_dashboard(self, page):
            self.page_header(page, "Dashboard", "Verified receipts only - unverified ones never count.")
            cards = ctk.CTkFrame(page, fg_color="transparent")
            cards.pack(fill="x")
            self.stat_labels = {}
            for index, title in enumerate(("Total spending", "Receipts verified", "Total tax paid",
                                           "Waiting for review")):
                card = ctk.CTkFrame(cards, fg_color=SURFACE_2, corner_radius=12)
                card.grid(row=0, column=index, sticky="ew", padx=(0 if index == 0 else 10, 0))
                cards.grid_columnconfigure(index, weight=1)
                ctk.CTkLabel(card, text=title, text_color=TEXT_SECONDARY).pack(anchor="w", padx=16, pady=(12, 0))
                value = ctk.CTkLabel(card, text="—", font=ctk.CTkFont(size=28, weight="bold"),
                                     text_color=TEXT_PRIMARY)
                value.pack(anchor="w", padx=16, pady=(0, 12))
                self.stat_labels[title] = value
            lower = ctk.CTkFrame(page, fg_color="transparent")
            lower.pack(fill="both", expand=True, pady=(12, 0))
            lower.grid_columnconfigure(0, weight=3)
            lower.grid_columnconfigure(1, weight=2)
            lower.grid_rowconfigure(0, weight=1)
            chart_frame = ctk.CTkFrame(lower, fg_color=SURFACE, corner_radius=12)
            chart_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
            self.dashboard_figure = Figure(figsize=(6, 4), dpi=100, facecolor=SURFACE)
            self.dashboard_canvas = FigureCanvasTkAgg(self.dashboard_figure, master=chart_frame)
            self.dashboard_canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=8)
            recent_frame = ctk.CTkFrame(lower, fg_color=SURFACE_2, corner_radius=12)
            recent_frame.grid(row=0, column=1, sticky="nsew")
            ctk.CTkLabel(recent_frame, text="Recent receipts", font=self.header_font).pack(anchor="w", padx=14,
                                                                                         pady=(12, 4))
            self.recent_text = ctk.CTkTextbox(recent_frame, font=self.mono, fg_color=SURFACE_2, wrap="none")
            self.recent_text.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        def refresh_dashboard(self):
            receipts_df, _ = verified_tables(self.receipts)
            waiting = sum(1 for r in self.receipts.values() if r["status"] != "verified")
            total = cents_to_money(receipts_df["total_cents"].sum()) if not receipts_df.empty else Decimal("0.00")
            tax = cents_to_money(receipts_df["tax_cents"].sum()) if not receipts_df.empty else Decimal("0.00")
            self.stat_labels["Total spending"].configure(text=money_text(total))
            self.stat_labels["Receipts verified"].configure(text=str(len(receipts_df)))
            self.stat_labels["Total tax paid"].configure(text=money_text(tax))
            self.stat_labels["Waiting for review"].configure(
                text=str(waiting), text_color=STATUS_YELLOW if waiting else TEXT_PRIMARY)

            self.dashboard_figure.clear()
            axes = self.dashboard_figure.add_subplot(111)
            style_axes(axes, "Spending by category")
            if receipts_df.empty:
                axes.text(0.5, 0.5, "No verified receipts yet.\nGo to Receipt Import to get started.",
                          ha="center", va="center", color=TEXT_SECONDARY, transform=axes.transAxes)
                axes.set_xticks([])
                axes.set_yticks([])
            else:
                by_category = receipts_df.groupby("category")["total_cents"].sum().sort_values()
                bars = axes.barh(list(by_category.index), [c / 100 for c in by_category.values], height=0.6,
                                 color=[CATEGORY_COLORS.get(c, SERIES_COLOR) for c in by_category.index])
                for bar, cents in zip(bars, by_category.values):
                    axes.text(bar.get_width(), bar.get_y() + bar.get_height() / 2,
                              f"  {money_text(cents_to_money(cents))}", va="center", color=TEXT_SECONDARY,
                              fontsize=9)
                axes.set_xlim(0, by_category.max() / 100 * 1.3)
                axes.grid(axis="y", visible=False)
                axes.tick_params(axis="x", labelbottom=False)
            self.dashboard_figure.tight_layout()
            self.dashboard_canvas.draw_idle()

            chunks = []
            ordered = sorted(self.receipts.values(), key=lambda r: r.get("saved_at") or r["imported_at"],
                             reverse=True)[:14]
            for record in ordered:
                color = RECEIPT_STATUS_COLORS.get(record["status"], STATUS_GREY)
                if record["status"] == "verified" and record.get("final"):
                    final = record["final"]
                    line = f"{final['date']}  {final['store'][:16]:<16} {money_text(to_money(final['total'])):>9}\n"
                else:
                    line = f"{'(not saved)':<10}  {record['file_name'][:16]:<16} {record['status']:>9}\n"
                chunks += [("● ", color), (line, None)]
            self.write_text(self.recent_text, chunks or [("Nothing imported yet.", None)])

        # =========================================================== IMPORT PAGE
        def build_import_page(self, page):
            self.page_header(page, "Receipt Import", "Upload photos, import a folder, or scan with the webcam.")
            buttons = ctk.CTkFrame(page, fg_color="transparent")
            buttons.pack(fill="x", pady=(0, 10))
            gold = {"fg_color": VCU_GOLD, "hover_color": VCU_GOLD_DARK, "text_color": "#000000"}
            plain = {"fg_color": "#2a2a28", "hover_color": "#3a3a38"}
            for text, command, style in (("Upload photo(s)…", self.import_files, gold),
                                         ("Import a folder…", self.import_folder, plain),
                                         ("Import inbox folder", self.import_inbox, plain),
                                         ("Open inbox folder", self.open_inbox, plain),
                                         ("Scan with webcam…", self.open_webcam, plain),
                                         ("Load sample receipts", self.load_samples, plain)):
                ctk.CTkButton(buttons, text=text, command=command, **style).pack(side="left", padx=(0, 8))
            body = ctk.CTkFrame(page, fg_color="transparent")
            body.pack(fill="both", expand=True)
            body.grid_columnconfigure(1, weight=1)
            body.grid_rowconfigure(0, weight=1)
            left = ctk.CTkFrame(body, fg_color=SURFACE_2, corner_radius=12, width=420)
            left.grid(row=0, column=0, sticky="nsw", padx=(0, 12))
            left.pack_propagate(False)
            ctk.CTkLabel(left, text="Receipts in this data set", font=self.header_font).pack(anchor="w", padx=14,
                                                                                           pady=(12, 4))
            self.receipt_list = ctk.CTkScrollableFrame(left, fg_color=SURFACE_2)
            self.receipt_list.pack(fill="both", expand=True, padx=6)
            actions = ctk.CTkFrame(left, fg_color="transparent")
            actions.pack(fill="x", padx=10, pady=10)
            ctk.CTkButton(actions, text="Read + verify selected", command=self.process_selected, **gold).pack(
                fill="x", pady=2)
            ctk.CTkButton(actions, text="Read + verify ALL new receipts", command=self.process_all_new,
                          **plain).pack(fill="x", pady=2)
            ctk.CTkButton(actions, text="Remove selected receipt", command=self.remove_selected,
                          fg_color="#3a2020", hover_color="#5a2a2a").pack(fill="x", pady=2)
            right = ctk.CTkFrame(body, fg_color=SURFACE, corner_radius=12)
            right.grid(row=0, column=1, sticky="nsew")
            self.import_image_label = ctk.CTkLabel(right, text="Select a receipt to see the original photo.",
                                                   text_color=TEXT_SECONDARY)
            self.import_image_label.pack(fill="both", expand=True, padx=10, pady=10)
            self.import_info_label = ctk.CTkLabel(right, text="", text_color=TEXT_SECONDARY, justify="left")
            self.import_info_label.pack(anchor="w", padx=14, pady=(0, 10))

        def refresh_import_page(self):
            for widget in self.receipt_list.winfo_children():
                widget.destroy()
            if not self.receipts:
                ctk.CTkLabel(self.receipt_list, text="No receipts yet.\nTry 'Load sample receipts'.",
                             text_color=TEXT_SECONDARY).pack(pady=20)
            for receipt_id, record in sorted(self.receipts.items(), key=lambda kv: kv[1]["file_name"]):
                color = RECEIPT_STATUS_COLORS.get(record["status"], STATUS_GREY)
                selected = receipt_id == self.current_id
                text = f"●  {record['file_name']}\n     {record['status'].replace('_', ' ')}"
                ctk.CTkButton(self.receipt_list, text=text, anchor="w", height=44, text_color=color,
                              fg_color="#3a3a38" if selected else "transparent", hover_color="#2f2f2d",
                              command=lambda rid=receipt_id: self.select_receipt(rid)).pack(fill="x", pady=1)
            record = self.current_record()
            if record:
                self.update_idletasks()
                width = max(self.import_image_label.winfo_width(), 500)
                height = max(self.import_image_label.winfo_height() - 20, 500)
                preview = self.image_preview(record_image_path(record, self.dataset_key()), width, height)
                self.import_image_label.configure(image=preview, text="" if preview else "Could not open photo")
                final = record.get("final") or {}
                info = f"{record['file_name']}   ·   source: {record['source']}   ·   imported {record['imported_at']}"
                if final:
                    info += f"\nSaved: {final['store']}  {final['date']}  {money_text(to_money(final['total']))}"
                self.import_info_label.configure(text=info)

        def select_receipt(self, receipt_id):
            self.current_id = receipt_id
            self.refresh_import_page()

        def add_images(self, paths, source):
            """Import photos into the current data set, skipping duplicates."""
            added, duplicates, failed = 0, 0, []
            for path in paths:
                path = Path(path)
                if path.suffix.lower() not in IMAGE_EXTENSIONS:
                    continue
                try:
                    with Image.open(path) as test_image:
                        test_image.verify()          # make sure it's a real image
                    receipt_id = file_hash(path)
                    if receipt_id in self.receipts:
                        duplicates += 1
                        continue
                    record, _ = new_receipt_record(path, self.dataset_key(), source)
                    self.receipts[record["id"]] = record
                    self.current_id = record["id"]
                    added += 1
                except (OSError, ValueError) as error:
                    failed.append(f"{path.name}: {error}")
            self.save()
            message = f"Imported {added} receipt(s)."
            if duplicates:
                message += f" Skipped {duplicates} duplicate photo(s)."
            if failed:
                message += f" {len(failed)} file(s) could not be opened."
                messagebox.showwarning(APP_NAME, "These files could not be imported:\n" + "\n".join(failed))
            self.set_status(message)
            self.show_page("Import")

        def import_files(self):
            paths = filedialog.askopenfilenames(
                title="Choose receipt photos",
                filetypes=[("Images", " ".join(f"*{e}" for e in sorted(IMAGE_EXTENSIONS))), ("All files", "*.*")])
            if paths:
                self.add_images(paths, "upload")

        def import_folder(self):
            folder = filedialog.askdirectory(title="Choose a folder of receipt photos")
            if folder:
                self.add_images(sorted(Path(folder).iterdir()), "folder")

        def import_inbox(self):
            inbox = dataset_folder(self.dataset_key()) / "inbox"
            self.add_images(sorted(inbox.iterdir()), "inbox")

        def open_inbox(self):
            inbox = dataset_folder(self.dataset_key()) / "inbox"
            try:
                os.startfile(inbox)        # Windows: opens File Explorer
            except AttributeError:
                messagebox.showinfo(APP_NAME, f"Inbox folder:\n{inbox}")

        def load_samples(self):
            if self.dataset_name != "Sample data":
                self.dataset_menu.set("Sample data")
                self.change_dataset("Sample data")
            paths = create_sample_receipts()
            self.add_images(paths, "sample")
            self.set_status(f"{len(paths)} sample receipts are ready in '{SAMPLE_IMAGE_FOLDER.name}'. "
                            "Click 'Read + verify ALL new receipts'.")

        def remove_selected(self):
            record = self.current_record()
            if record and messagebox.askyesno(APP_NAME, f"Remove {record['file_name']} from this data set?"):
                del self.receipts[record["id"]]
                self.current_id = next(iter(self.receipts), None)
                self.save()
                self.refresh_import_page()

        # ----------------------------------------------------- processing
        def process_receipts(self, receipt_ids, readers=("a", "b")):
            """Run the chosen readers (+ verification) on several receipts."""
            dataset_key, model, tesseract_path = self.dataset_key(), self.model, self.tesseract_path
            jobs = [(rid, record_image_path(self.receipts[rid], dataset_key), self.receipts[rid]["file_name"])
                    for rid in receipt_ids]

            def work(report):
                results = {}
                for number, (receipt_id, image_path, name) in enumerate(jobs, start=1):
                    results[receipt_id] = {}
                    if "a" in readers:
                        report(f"[{number}/{len(jobs)}] {name}: Reader A (OCR + Gemma text)…")
                        results[receipt_id]["a"] = run_reader_a(image_path, model, tesseract_path)
                    if "b" in readers:
                        report(f"[{number}/{len(jobs)}] {name}: Reader B (Gemma vision)…")
                        results[receipt_id]["b"] = run_reader_b(image_path, model)
                return results

            def done(results):
                problems = []
                for receipt_id, result in results.items():
                    record = self.receipts.get(receipt_id)
                    if record is None:
                        continue
                    for which, reader_result in result.items():
                        record[f"reader_{which}"] = reader_result      # new reading replaces old one
                        if not reader_result["ok"]:
                            problems.append(f"{record['file_name']} Reader {which.upper()}: {reader_result['error']}")
                    record["followups"], record["final"] = [], None   # readings changed -> re-verify
                    self.verify_record(record)
                self.save()
                self.set_status(f"Finished {len(results)} receipt(s)." +
                                (f" {len(problems)} reader problem(s)." if problems else ""))
                if problems:
                    messagebox.showwarning(APP_NAME, "Some readers had problems:\n\n" + "\n".join(problems[:12]))
                self.show_page(self.current_page)

            self.run_in_background(f"Reading {len(jobs)} receipt(s)…", work, done)

        def verify_record(self, record):
            record["verification"] = verify_receipt(record)
            if record["status"] != "verified" or record.get("final") is None:
                record["status"] = record["verification"]["overall"]

        def confirm_unverify(self, record):
            if record["status"] == "verified":
                if not messagebox.askyesno(APP_NAME, "This receipt is already saved as verified. Changing it "
                                                     "will un-verify it until you save it again. Continue?"):
                    return False
                record["status"], record["final"], record["saved_at"] = "read", None, None
            return True

        def process_selected(self):
            record = self.current_record()
            if record and self.confirm_unverify(record):
                self.process_receipts([record["id"]])

        def process_all_new(self):
            new_ids = [rid for rid, r in self.receipts.items() if r["status"] == "new"]
            if not new_ids:
                messagebox.showinfo(APP_NAME, "There are no new (unread) receipts.")
                return
            self.process_receipts(sorted(new_ids, key=lambda rid: self.receipts[rid]["file_name"]))

        # ========================================================= READERS PAGE
        def build_readers_page(self, page):
            self.page_header(page, "Dual AI Reading", "Two independent readers. Reader B never sees Reader A.")
            top = ctk.CTkFrame(page, fg_color="transparent")
            top.pack(fill="x", pady=(0, 8))
            self.readers_chooser = self.receipt_chooser(top, self.choose_from_menu)
            self.readers_chooser.pack(side="left")
            gold = {"fg_color": VCU_GOLD, "hover_color": VCU_GOLD_DARK, "text_color": "#000000"}
            ctk.CTkButton(top, text="Run Reader A", command=lambda: self.run_one_reader("a"), **gold).pack(
                side="left", padx=(10, 4))
            ctk.CTkButton(top, text="Run Reader B", command=lambda: self.run_one_reader("b"), **gold).pack(
                side="left", padx=4)
            ctk.CTkButton(top, text="Run both", command=self.process_selected, fg_color="#2a2a28",
                          hover_color="#3a3a38").pack(side="left", padx=4)
            ctk.CTkButton(top, text="Go to Verification →", command=lambda: self.show_page("Verification"),
                          fg_color="#2a2a28", hover_color="#3a3a38").pack(side="right")
            body = ctk.CTkFrame(page, fg_color="transparent")
            body.pack(fill="both", expand=True)
            body.grid_columnconfigure((1, 2), weight=1)
            body.grid_rowconfigure(0, weight=1)
            self.readers_image = ctk.CTkLabel(body, text="", width=300, fg_color=SURFACE, corner_radius=12)
            self.readers_image.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
            self.reader_tabs = {}
            for column, which, title in ((1, "a", "Reader A — Tesseract OCR + Gemma 4 text"),
                                         (2, "b", "Reader B — Gemma 4 vision")):
                panel = ctk.CTkFrame(body, fg_color=SURFACE_2, corner_radius=12)
                panel.grid(row=0, column=column, sticky="nsew", padx=(0, 10 if column == 1 else 0))
                ctk.CTkLabel(panel, text=title, font=self.header_font, text_color=VCU_GOLD).pack(anchor="w",
                                                                                               padx=12, pady=(10, 0))
                tabs = ctk.CTkTabview(panel, fg_color=SURFACE_2, segmented_button_selected_color=VCU_GOLD,
                                      segmented_button_selected_hover_color=VCU_GOLD_DARK)
                tabs.pack(fill="both", expand=True, padx=6, pady=(0, 6))
                names = ["Fields", "Raw OCR", "Cleanup"] if which == "a" else ["Fields", "Model output"]
                boxes = {}
                for name in names:
                    tabs.add(name)
                    box = ctk.CTkTextbox(tabs.tab(name), font=self.mono, wrap="word", fg_color=SURFACE)
                    box.pack(fill="both", expand=True)
                    boxes[name] = box
                self.reader_tabs[which] = boxes

        def reader_field_chunks(self, reader):
            if reader is None:
                return [("Not run yet.", STATUS_GREY)]
            if not reader["ok"]:
                return [(f"✗ Reader failed after {reader['seconds']} s:\n\n{reader['error']}", STATUS_RED)]
            fields = reader["fields"]
            chunks = [(f"✓ Finished in {reader['seconds']} s with {reader['model']}\n\n", STATUS_GREEN)]
            chunks.append((f"Store     {fields['store'] or '—'}\n"
                           f"Date      {fields['date_as_printed'] or '—'}  →  {fields['date'] or 'not a date'}\n"
                           f"Category  {fields['category']}\n\nItems\n", None))
            for item in fields["items"]:
                chunks.append((f"  {item['name'][:28]:<28} {money_text(to_money(item['price'])):>10}\n", None))
            if not fields["items"]:
                chunks.append(("  (none)\n", STATUS_YELLOW))
            chunks.append((f"\nSubtotal  {money_text(to_money(fields['subtotal']))}\n"
                           f"Tax       {money_text(to_money(fields['tax']))}"
                           f"{'   (lines: ' + ', '.join(fields['tax_lines']) + ')' if len(fields['tax_lines']) > 1 else ''}\n"
                           f"Total     {money_text(to_money(fields['total']))}\n", None))
            if fields["notes"]:
                chunks.append((f"\nNotes: {fields['notes']}\n", STATUS_YELLOW))
            if fields["unparseable"]:
                chunks.append((f"\nNot clear numbers (left blank): {'; '.join(fields['unparseable'])}\n", STATUS_YELLOW))
            return chunks

        def refresh_readers_page(self):
            self.sync_chooser(self.readers_chooser)
            record = self.current_record()
            if not record:
                for boxes in self.reader_tabs.values():
                    for box in boxes.values():
                        self.write_text(box, [("Import a receipt first.", STATUS_GREY)])
                return
            preview = self.image_preview(record_image_path(record, self.dataset_key()), 300, 640)
            self.readers_image.configure(image=preview, text="")
            reader_a, reader_b = record.get("reader_a"), record.get("reader_b")
            self.write_text(self.reader_tabs["a"]["Fields"], self.reader_field_chunks(reader_a))
            self.write_text(self.reader_tabs["b"]["Fields"], self.reader_field_chunks(reader_b))
            ocr = (reader_a or {}).get("ocr")
            if ocr:
                self.write_text(self.reader_tabs["a"]["Raw OCR"],
                                [(f"Average OCR confidence: {ocr['average_confidence']:.0f}%  ·  "
                                  f"{ocr['line_count']} lines\n\n", STATUS_GREY), (ocr["raw_text"], None)])
                chunks = [("Image preparation:\n", VCU_GOLD)]
                chunks += [(f"  • {step}\n", None) for step in ocr["preprocess_steps"]]
                chunks.append(("\nCharacter fixes inside prices (raw text is kept):\n", VCU_GOLD))
                for change in ocr["changes"] or []:
                    chunks.append((f"  line {change['line']}: '{change['before']}' → '{change['after']}'"
                                   f"{'   (uncertain)' if change['uncertain'] else ''}\n",
                                   STATUS_YELLOW if change["uncertain"] else None))
                if not ocr["changes"]:
                    chunks.append(("  none needed\n", None))
                chunks.append(("\nLikely prices Python found:\n", VCU_GOLD))
                for price in ocr["likely_prices"]:
                    chunks.append((f"  line {price['line']:>2}  {price['value']:>8}  {price['kind']}\n", None))
                if ocr["low_confidence_lines"]:
                    chunks.append(("\nLow-confidence lines (hard to read):\n", VCU_GOLD))
                    chunks += [(f"  {line}\n", STATUS_YELLOW) for line in ocr["low_confidence_lines"]]
                chunks.append(("\nCleaned text sent to Gemma:\n", VCU_GOLD))
                chunks.append((ocr["clean_text"], None))
                self.write_text(self.reader_tabs["a"]["Cleanup"], chunks)
            else:
                for name in ("Raw OCR", "Cleanup"):
                    self.write_text(self.reader_tabs["a"][name], [("No OCR yet.", STATUS_GREY)])
            self.write_text(self.reader_tabs["b"]["Model output"],
                            [((reader_b or {}).get("raw_response") or "No output yet.", None)])

        def run_one_reader(self, which):
            record = self.current_record()
            if record and self.confirm_unverify(record):
                self.process_receipts([record["id"]], readers=(which,))

        # ==================================================== VERIFICATION PAGE
        def build_verification_page(self, page):
            self.page_header(page, "Verification Center",
                             "Python checks the numbers. Green = verified, Yellow = needs review, Red = error.")
            top = ctk.CTkFrame(page, fg_color="transparent")
            top.pack(fill="x", pady=(0, 8))
            self.verify_chooser = self.receipt_chooser(top, self.choose_from_menu)
            self.verify_chooser.pack(side="left")
            plain = {"fg_color": "#2a2a28", "hover_color": "#3a3a38"}
            ctk.CTkButton(top, text="Re-run checks", command=self.rerun_verification, width=110, **plain).pack(
                side="left", padx=(10, 4))
            ctk.CTkButton(top, text="Ask Gemma follow-up", command=self.ask_followups, width=150, **plain).pack(
                side="left", padx=4)
            self.error_menu = ctk.CTkOptionMenu(top, values=["Inject test error…"] + list(TEST_ERRORS.values()),
                                                command=self.inject_error, width=260, fg_color="#3a2a10",
                                                button_color="#5a3f10")
            self.error_menu.pack(side="left", padx=4)
            ctk.CTkButton(top, text="Clear test errors", command=self.clear_errors, width=120, **plain).pack(
                side="left", padx=4)
            self.save_button = ctk.CTkButton(top, text="Save as verified ✓", command=self.save_verified,
                                             fg_color=STATUS_GREEN, hover_color="#24965a", text_color="#000000")
            self.save_button.pack(side="right")
            self.overall_label = ctk.CTkLabel(page, text="", height=36, corner_radius=8,
                                              font=self.header_font, text_color="#000000")
            self.overall_label.pack(fill="x", pady=(0, 8))
            body = ctk.CTkFrame(page, fg_color="transparent")
            body.pack(fill="both", expand=True)
            body.grid_columnconfigure(0, weight=3)
            body.grid_columnconfigure(1, weight=2)
            body.grid_rowconfigure(0, weight=1)
            self.verify_text = ctk.CTkTextbox(body, font=self.mono, wrap="none", fg_color=SURFACE)
            self.verify_text.grid(row=0, column=0, sticky="nsew", padx=(0, 10))

            form = ctk.CTkScrollableFrame(body, fg_color=SURFACE_2, corner_radius=12,
                                          label_text="Corrections (your values always win)")
            form.grid(row=0, column=1, sticky="nsew")
            self.correction_entries = {}
            for field, label in (("store", "Store"), ("date", "Date (YYYY-MM-DD or MM/DD/YYYY)"),
                                 ("subtotal", "Subtotal"), ("tax", "Tax"), ("total", "Total")):
                ctk.CTkLabel(form, text=label, text_color=TEXT_SECONDARY).pack(anchor="w", padx=8, pady=(6, 0))
                entry = ctk.CTkEntry(form)
                entry.pack(fill="x", padx=8)
                self.correction_entries[field] = entry
            ctk.CTkLabel(form, text="Category", text_color=TEXT_SECONDARY).pack(anchor="w", padx=8, pady=(6, 0))
            self.category_menu = ctk.CTkOptionMenu(form, values=CATEGORIES, fg_color="#2a2a28",
                                                   button_color="#3a3a38")
            self.category_menu.pack(fill="x", padx=8)
            ctk.CTkLabel(form, text="Items - one per line:  name | price", text_color=TEXT_SECONDARY).pack(
                anchor="w", padx=8, pady=(6, 0))
            self.items_box = ctk.CTkTextbox(form, height=170, font=self.mono)
            self.items_box.pack(fill="x", padx=8)
            self.accept_var = tk.BooleanVar(value=False)
            ctk.CTkCheckBox(form, text="Values are correct as printed,\neven if the math doesn't add up",
                            variable=self.accept_var).pack(anchor="w", padx=8, pady=8)
            ctk.CTkButton(form, text="Apply my corrections", command=self.apply_corrections,
                          fg_color=VCU_GOLD, hover_color=VCU_GOLD_DARK, text_color="#000000").pack(fill="x",
                                                                                                padx=8, pady=2)
            ctk.CTkButton(form, text="Confirm all yellow items", command=self.confirm_reviews,
                          fg_color="#4a3f10", hover_color="#6a5a18").pack(fill="x", padx=8, pady=2)
            ctk.CTkButton(form, text="Undo my corrections", command=self.clear_corrections, fg_color="#2a2a28",
                          hover_color="#3a3a38").pack(fill="x", padx=8, pady=(2, 10))

        def status_chunk(self, status):
            label, color = STATUS_STYLE.get(status, (status, STATUS_GREY))
            return (f"● {label}", color)

        def refresh_verification_page(self):
            self.sync_chooser(self.verify_chooser)
            record = self.current_record()
            if not record:
                self.write_text(self.verify_text, [("Import and read a receipt first.", STATUS_GREY)])
                self.overall_label.configure(text="", fg_color="transparent")
                return
            if record.get("verification") is None and (record.get("reader_a") or record.get("reader_b")):
                self.verify_record(record)
            verification = record.get("verification")
            if verification is None:
                self.write_text(self.verify_text, [("This receipt hasn't been read yet. Use 'Read + verify' "
                                                    "on the Import page.", STATUS_GREY)])
                self.overall_label.configure(text="NOT READ YET", fg_color=STATUS_GREY)
                return

            overall = "verified" if record["status"] == "verified" else verification["overall"]
            banner = {"verified": ("✓ SAVED AS VERIFIED", STATUS_GREEN),
                      "ready": ("✓ ALL CHECKS PASSED - ready to save", STATUS_GREEN),
                      "needs_review": ("! NEEDS REVIEW - confirm or correct the yellow items", STATUS_YELLOW),
                      "error": ("✗ UNRESOLVED ERRORS - ask Gemma a follow-up or correct the red items",
                                STATUS_RED)}[overall]
            self.overall_label.configure(text=banner[0], fg_color=banner[1])
            self.save_button.configure(state="normal" if overall == "ready" else "disabled")

            chunks = []
            if record.get("injected_errors"):
                chunks.append(("⚠ TEST ERRORS INJECTED (original readings unchanged): " +
                               "; ".join(TEST_ERRORS[e] for e in record["injected_errors"]) + "\n\n", STATUS_YELLOW))
            chunks.append(("FIELD      READER A          READER B          FINAL             STATUS\n", VCU_GOLD))
            for field in ("store", "date", "category", "subtotal", "tax", "total"):
                entry = verification["fields"][field]
                show = (lambda v: money_text(to_money(v)) if v else "—") if field in ("subtotal", "tax", "total") \
                    else (lambda v: v or "—")
                chunks.append((f"{field:<10} {show(entry['a'])[:16]:<17} {show(entry['b'])[:16]:<17} "
                               f"{show(entry['value'])[:16]:<17} ", None))
                chunks.append(self.status_chunk(entry["status"]))
                chunks.append((f"\n{'':<11}↳ {entry['how']}\n", STATUS_GREY))
            chunks.append(("\nITEMS                         READER A   READER B   FINAL\n", VCU_GOLD))
            for item in verification["items"]:
                chunks.append((f"{item['name'][:29]:<29} {money_text(to_money(item['a_price'])) if item['a_price'] else '—':>9}  "
                               f"{money_text(to_money(item['b_price'])) if item['b_price'] else '—':>9}  "
                               f"{money_text(to_money(item['price'])) if item['price'] else '—':>9}  ", None))
                chunks.append(self.status_chunk(item["status"]))
                chunks.append(("\n", None))
            chunks.append((f"{'Sum of items':<52}{money_text(to_money(verification['item_sum'])) if verification['item_sum'] else '—':>9}\n",
                           None))
            chunks.append(("\nCHECKS\n", VCU_GOLD))
            check_colors = {"pass": STATUS_GREEN, "review": STATUS_YELLOW, "error": STATUS_RED}
            for check in verification["checks"]:
                chunks.append((f"● {check['name']}\n", check_colors.get(check["status"], STATUS_GREY)))
                chunks += [(f"     {line}\n", None) for line in check["details"]]
            chunks.append(("\nAUTOMATIC REPAIRS\n", VCU_GOLD))
            chunks += [(f"  🔧 {repair}\n", STATUS_GREEN) for repair in verification["repairs"]] or \
                [("  none needed\n", None)]
            chunks.append(("\nNEEDS YOUR ATTENTION\n", VCU_GOLD))
            open_issues = [i for i in verification["issues"] if not i["resolved"]]
            for issue in open_issues:
                chunks.append((f"  ● {issue['message']}\n", STATUS_RED if issue["severity"] == "error"
                               else STATUS_YELLOW))
            for issue in verification["issues"]:
                if issue["resolved"]:
                    chunks.append((f"  ✓ {issue['message']}  ({issue['resolved_how']})\n", STATUS_GREEN))
            if not verification["issues"]:
                chunks.append(("  nothing\n", STATUS_GREEN))
            if verification["questions"]:
                chunks.append(("\nFOLLOW-UP QUESTIONS FOR GEMMA (click 'Ask Gemma follow-up')\n", VCU_GOLD))
                for question in verification["questions"]:
                    chunks.append((f"  ? {question['text']}"
                                   f"{'  [already asked - please correct it yourself]' if question['already_asked'] else ''}\n",
                                   STATUS_YELLOW))
            if record.get("followups"):
                chunks.append(("\nGEMMA FOLLOW-UP ANSWERS\n", VCU_GOLD))
                for answer in record["followups"]:
                    result = f"'{answer['value']}'" if answer["readable"] else "unreadable"
                    chunks.append((f"  {answer['field']}: {result} - {answer['explanation']}\n", None))
            if verification.get("answer_key"):
                chunks.append((f"\n{verification['answer_key']}\n", STATUS_GREY))
            self.write_text(self.verify_text, chunks)
            self.fill_correction_form(record)

        def fill_correction_form(self, record):
            fields = record["verification"]["fields"]
            overrides = record.get("user_overrides", {})
            for field, entry in self.correction_entries.items():
                entry.delete(0, "end")
                value = overrides.get(field) or fields[field]["value"]
                entry.insert(0, value or "")
            self.category_menu.set(overrides.get("category") or fields["category"]["value"] or "Other")
            items = overrides.get("items")
            if items is None:
                items = [{"name": it["name"], "price": it["price"]} for it in record["verification"]["items"]]
            self.items_box.delete("1.0", "end")
            self.items_box.insert("1.0", "\n".join(f"{it['name']} | {it['price']}" for it in items))
            self.accept_var.set(bool(record.get("accept_inconsistent")))

        def rerun_verification(self):
            record = self.current_record()
            if record:
                self.verify_record(record)
                self.save()
                self.refresh_verification_page()

        def inject_error(self, label):
            self.error_menu.set("Inject test error…")
            record = self.current_record()
            code = next((c for c, text in TEST_ERRORS.items() if text == label), None)
            if not record or not code or not self.confirm_unverify(record):
                return
            if code not in record["injected_errors"]:
                record["injected_errors"].append(code)
            record["followups"] = []
            self.verify_record(record)
            self.save()
            self.refresh_verification_page()

        def clear_errors(self):
            record = self.current_record()
            if record and record.get("injected_errors") and self.confirm_unverify(record):
                record["injected_errors"], record["followups"] = [], []
                self.verify_record(record)
                self.save()
                self.refresh_verification_page()

        def ask_followups(self):
            record = self.current_record()
            if not record or not record.get("verification"):
                return
            questions = [q for q in record["verification"]["questions"] if not q["already_asked"]]
            if not questions:
                messagebox.showinfo(APP_NAME, "There are no new questions for Gemma. If something is still red, "
                                              "please correct it yourself in the Corrections panel.")
                return
            image_path, model = record_image_path(record, self.dataset_key()), self.model

            def work(report):
                answers = []
                for number, question in enumerate(questions, start=1):
                    report(f"Asking Gemma follow-up {number}/{len(questions)}…")
                    answers.append(ask_followup_question(question, image_path, model))
                return answers

            def done(answers):
                record["followups"].extend(answers)
                self.verify_record(record)
                self.save()
                unreadable = sum(1 for a in answers if not a["readable"])
                self.set_status(f"Gemma answered {len(answers)} question(s)" +
                                (f"; {unreadable} unreadable - please enter those yourself." if unreadable else "."))
                self.refresh_verification_page()

            self.run_in_background("Asking Gemma follow-up questions…", work, done)

        def apply_corrections(self):
            record = self.current_record()
            if not record or not record.get("verification") or not self.confirm_unverify(record):
                return
            fields = record["verification"]["fields"]
            overrides, problems = {}, []
            for field, entry in self.correction_entries.items():
                text = entry.get().strip()
                if field in ("subtotal", "tax", "total"):
                    if text and to_money(text) is None:
                        problems.append(f"{field}: '{text}' is not a money amount")
                    elif text and money_str(to_money(text)) != fields[field]["value"]:
                        overrides[field] = money_str(to_money(text))
                elif field == "date":
                    parsed = parse_receipt_date(text)
                    if text and parsed is None:
                        problems.append(f"date: '{text}' is not a date")
                    elif parsed and parsed.isoformat() != fields["date"]["value"]:
                        overrides["date"] = parsed.isoformat()
                elif text and text != fields[field]["value"]:
                    overrides[field] = text
            if self.category_menu.get() != fields["category"]["value"]:
                overrides["category"] = self.category_menu.get()
            new_items = []
            for number, line in enumerate(self.items_box.get("1.0", "end").splitlines(), start=1):
                if not line.strip():
                    continue
                name, _, price = line.rpartition("|")
                if not name.strip() or to_money(price) is None:
                    problems.append(f"item line {number}: use 'name | price'")
                    continue
                new_items.append({"name": name.strip(), "price": money_str(to_money(price))})
            current_items = [{"name": it["name"], "price": it["price"]} for it in record["verification"]["items"]]
            if new_items != current_items:
                overrides["items"] = new_items
            if problems:
                messagebox.showerror(APP_NAME, "Please fix:\n" + "\n".join(problems))
                return
            record["user_overrides"].update(overrides)
            record["accept_inconsistent"] = bool(self.accept_var.get())
            self.verify_record(record)
            self.save()
            self.set_status(f"Applied {len(overrides)} correction(s).")
            self.refresh_verification_page()

        def clear_corrections(self):
            record = self.current_record()
            if record and self.confirm_unverify(record):
                record["user_overrides"], record["confirmed_keys"], record["accept_inconsistent"] = {}, [], False
                self.verify_record(record)
                self.save()
                self.refresh_verification_page()

        def confirm_reviews(self):
            record = self.current_record()
            if not record or not record.get("verification"):
                return
            reviews = [i for i in record["verification"]["issues"] if i["severity"] == "review" and not i["resolved"]]
            if not reviews:
                messagebox.showinfo(APP_NAME, "There are no yellow items to confirm.")
                return
            text = "\n".join(f"• {i['message']}" for i in reviews)
            if messagebox.askyesno(APP_NAME, f"Have you checked these against the photo?\n\n{text}"):
                record["confirmed_keys"] = sorted(set(record["confirmed_keys"]) | {i["key"] for i in reviews})
                self.verify_record(record)
                self.save()
                self.refresh_verification_page()

        def save_verified(self):
            record = self.current_record()
            if not record:
                return
            self.verify_record(record)            # always re-check right before saving
            if record["verification"]["overall"] != "ready":
                messagebox.showwarning(APP_NAME, "This receipt still has unresolved items, so it can't be saved "
                                                 "as verified.")
                self.refresh_verification_page()
                return
            duplicate = find_duplicate(record, self.receipts)
            if duplicate and not messagebox.askyesno(
                    APP_NAME, f"This looks like a duplicate of {duplicate['file_name']} (same store, date and "
                              "total). Save it anyway?"):
                return
            record["final"] = build_final_record(record["verification"])
            record["status"] = "verified"
            record["saved_at"] = datetime.now().isoformat(timespec="seconds")
            self.save()
            message = f"Saved {record['final']['store']} {money_text(to_money(record['final']['total']))} as verified."
            try:
                export_to_excel(self.receipts, dataset_folder(self.dataset_key()) / "RamLedger_Expenses.xlsx")
                message += " Excel file updated."
            except PermissionError:
                message += " (Excel file is open - close it and use Export on the Reports page.)"
            self.set_status(message)
            self.next_unverified()

        def next_unverified(self):
            waiting = sorted((r for r in self.receipts.values() if r["status"] != "verified"),
                             key=lambda r: r["file_name"])
            if waiting:
                self.current_id = waiting[0]["id"]
            self.refresh_verification_page()

        # ========================================================= REPORTS PAGE
        def build_reports_page(self, page):
            self.page_header(page, "Expense Reports", "Hover over a bar for its value. Use the toolbar to zoom.")
            top = ctk.CTkFrame(page, fg_color="transparent")
            top.pack(fill="x", pady=(0, 8))
            ctk.CTkLabel(top, text="Period:").pack(side="left")
            self.period_menu = ctk.CTkOptionMenu(top, values=["All time"], command=lambda _: self.refresh_reports_page(),
                                                 fg_color="#2a2a28", button_color="#3a3a38")
            self.period_menu.pack(side="left", padx=8)
            ctk.CTkLabel(top, text="Category:").pack(side="left", padx=(10, 0))
            self.report_category_menu = ctk.CTkOptionMenu(top, values=["All categories"] + CATEGORIES,
                                                          command=lambda _: self.refresh_reports_page(),
                                                          fg_color="#2a2a28", button_color="#3a3a38")
            self.report_category_menu.pack(side="left", padx=8)
            ctk.CTkButton(top, text="Open Excel file", command=self.open_excel, fg_color="#2a2a28",
                          hover_color="#3a3a38").pack(side="right")
            ctk.CTkButton(top, text="Export to Excel", command=self.export_excel, fg_color=VCU_GOLD,
                          hover_color=VCU_GOLD_DARK, text_color="#000000").pack(side="right", padx=8)
            self.report_summary = ctk.CTkLabel(page, text="", text_color=TEXT_PRIMARY, font=self.header_font)
            self.report_summary.pack(anchor="w", pady=(0, 6))
            chart_frame = ctk.CTkFrame(page, fg_color=SURFACE, corner_radius=12)
            chart_frame.pack(fill="both", expand=True)
            self.report_figure = Figure(figsize=(10, 6), dpi=100, facecolor=SURFACE)
            self.report_canvas = FigureCanvasTkAgg(self.report_figure, master=chart_frame)
            toolbar = NavigationToolbar2Tk(self.report_canvas, chart_frame, pack_toolbar=False)
            toolbar.update()
            toolbar.pack(side="bottom", fill="x")
            self.report_canvas.get_tk_widget().pack(fill="both", expand=True, padx=6, pady=6)
            self.hover_targets, self.hover_note = [], None
            self.report_canvas.mpl_connect("motion_notify_event", self.on_chart_hover)

        def filtered_report_data(self):
            receipts_df, _ = verified_tables(self.receipts)
            months = sorted({d.strftime("%Y-%m") for d in receipts_df["date"]}, reverse=True) if not receipts_df.empty else []
            self.period_menu.configure(values=["All time"] + months)
            period = self.period_menu.get()
            if period != "All time":
                if period not in months:
                    self.period_menu.set("All time")
                else:
                    receipts_df = receipts_df[receipts_df["date"].dt.strftime("%Y-%m") == period]
            category = self.report_category_menu.get()
            if category != "All categories":
                receipts_df = receipts_df[receipts_df["category"] == category]
            return receipts_df

        def refresh_reports_page(self):
            receipts_df = self.filtered_report_data()
            if receipts_df.empty:
                self.report_summary.configure(text="No verified receipts for this selection.")
            else:
                total = cents_to_money(receipts_df["total_cents"].sum())
                tax = cents_to_money(receipts_df["tax_cents"].sum())
                self.report_summary.configure(
                    text=f"{len(receipts_df)} purchases  ·  {int(receipts_df['item_count'].sum())} items  ·  "
                         f"Total {money_text(total)}  ·  Tax {money_text(tax)}  ·  "
                         f"Average {money_text((total / len(receipts_df)).quantize(CENT))}")
            self.hover_targets = draw_report_charts(self.report_figure, receipts_df)
            self.hover_note = None
            self.report_canvas.draw_idle()

        def on_chart_hover(self, event):
            """Show a small tooltip with the exact value of the bar under the mouse."""
            if event.inaxes is None:
                if self.hover_note is not None:
                    self.hover_note.set_visible(False)
                    self.report_canvas.draw_idle()
                return
            for bar, text in self.hover_targets:
                if bar.axes is event.inaxes and bar.contains(event)[0]:
                    if self.hover_note is None or self.hover_note.axes is not event.inaxes:
                        if self.hover_note is not None:
                            self.hover_note.remove()
                        self.hover_note = event.inaxes.annotate(
                            "", xy=(0, 0), xytext=(12, 12), textcoords="offset points", color=TEXT_PRIMARY,
                            fontsize=9, bbox={"boxstyle": "round,pad=0.4", "fc": "#2f2f2d", "ec": "#555"})
                    self.hover_note.xy = (event.xdata, event.ydata)
                    self.hover_note.set_text(text)
                    self.hover_note.set_visible(True)
                    self.report_canvas.draw_idle()
                    return
            if self.hover_note is not None and self.hover_note.get_visible():
                self.hover_note.set_visible(False)
                self.report_canvas.draw_idle()

        def excel_path(self):
            return dataset_folder(self.dataset_key()) / "RamLedger_Expenses.xlsx"

        def export_excel(self):
            try:
                path = export_to_excel(self.receipts, self.excel_path())
                self.set_status(f"Exported verified receipts to {path}")
                messagebox.showinfo(APP_NAME, f"Saved:\n{path}")
            except PermissionError:
                messagebox.showerror(APP_NAME, "The Excel file is open in Excel. Close it and try again.")

        def open_excel(self):
            if not self.excel_path().exists():
                self.export_excel()
            try:
                os.startfile(self.excel_path())
            except AttributeError:
                messagebox.showinfo(APP_NAME, str(self.excel_path()))
            except OSError as error:
                messagebox.showerror(APP_NAME, str(error))

        # ============================================================ CHAT PAGE
        def build_chat_page(self, page):
            self.page_header(page, "Spending Chat", "Gemma only understands your question - Python computes every "
                                                    "number from your verified receipts.")
            examples = ctk.CTkFrame(page, fg_color="transparent")
            examples.pack(fill="x", pady=(0, 8))
            for question in ("How much did I spend this month?", "What category costs me the most?",
                             "How much did I spend at Walmart?", "What were my five most expensive purchases?",
                             "How much did I spend on groceries?", "Which day did I spend the most money?"):
                ctk.CTkButton(examples, text=question, height=28, fg_color="#2a2a28", hover_color="#3a3a38",
                              command=lambda q=question: self.send_chat(q)).pack(side="left", padx=(0, 6))
            self.chat_log = ctk.CTkTextbox(page, font=ctk.CTkFont(size=14), wrap="word", fg_color=SURFACE)
            self.chat_log.pack(fill="both", expand=True)
            self.chat_log.tag_config("you", foreground=VCU_GOLD)
            self.chat_log.tag_config("meta", foreground=STATUS_GREY)
            self.chat_log.insert("end", "Ask about your verified receipts.\n\n", "meta")
            self.chat_log.configure(state="disabled")
            bottom = ctk.CTkFrame(page, fg_color="transparent")
            bottom.pack(fill="x", pady=(8, 0))
            self.chat_entry = ctk.CTkEntry(bottom, placeholder_text="Type a question and press Enter…", height=38)
            self.chat_entry.pack(side="left", fill="x", expand=True)
            self.chat_entry.bind("<Return>", lambda _e: self.send_chat())
            self.use_gemma_var = tk.BooleanVar(value=True)
            ctk.CTkCheckBox(bottom, text="Use Gemma to understand", variable=self.use_gemma_var).pack(side="left",
                                                                                                     padx=8)
            ctk.CTkButton(bottom, text="Ask", width=80, height=38, command=self.send_chat, fg_color=VCU_GOLD,
                          hover_color=VCU_GOLD_DARK, text_color="#000000").pack(side="left")

        def chat_write(self, text, tag=None):
            self.chat_log.configure(state="normal")
            if tag:
                self.chat_log.insert("end", text, tag)
            else:
                self.chat_log.insert("end", text)
            self.chat_log.configure(state="disabled")
            self.chat_log.see("end")

        def send_chat(self, question=None):
            question = (question or self.chat_entry.get()).strip()
            if not question:
                return
            self.chat_entry.delete(0, "end")
            self.chat_write(f"You: {question}\n", "you")
            receipts_df, items_df = verified_tables(self.receipts)
            stores = sorted(set(receipts_df["store"])) if not receipts_df.empty else []
            use_gemma, model = self.use_gemma_var.get() and bool(self.installed_models), self.model

            def work(report):
                if use_gemma:
                    try:
                        return interpret_question_with_gemma(question, stores, model), "Gemma"
                    except Exception as error:
                        report(f"Gemma couldn't interpret it ({error}); using keyword rules.")
                return interpret_question_with_rules(question, stores), "keyword rules"

            def done(result):
                query, method = result
                answer = answer_spending_question(query, receipts_df, items_df)
                filters = {k: v for k, v in query.items() if v and k not in ("intent", "count")}
                self.chat_write(f"Ram Ledger: {answer}\n", None)
                self.chat_write(f"   query by {method}: {query['intent']}{' ' + str(filters) if filters else ''} · computed by Python "
                                f"from {len(receipts_df)} verified receipts\n\n", "meta")
                self.set_status("Ready.")

            self.run_in_background("Understanding your question…", work, done)

        # ========================================================== WEBCAM
        def open_webcam(self):
            WebcamWindow(self)

        def add_captured_image(self, path):
            self.add_images([path], "webcam")

        def on_close(self):
            if self.busy and not messagebox.askyesno(APP_NAME, "Ram Ledger is still working. Quit anyway?"):
                return
            self.destroy()

    class WebcamWindow(ctk.CTkToplevel):
        """Live webcam preview with a sharpness meter and a Capture button."""
        def __init__(self, app):
            super().__init__(app)
            self.app = app
            self.title("Scan a receipt with the webcam")
            self.geometry("900x720")
            self.camera = None
            self.last_frame = None
            self.preview = ctk.CTkLabel(self, text="Starting camera…")
            self.preview.pack(fill="both", expand=True, padx=10, pady=10)
            controls = ctk.CTkFrame(self, fg_color="transparent")
            controls.pack(fill="x", padx=10, pady=(0, 10))
            self.camera_menu = ctk.CTkOptionMenu(controls, values=["Camera 0", "Camera 1", "Camera 2"],
                                                 command=lambda _: self.start_camera())
            self.camera_menu.pack(side="left")
            self.sharpness_label = ctk.CTkLabel(controls, text="", width=320)
            self.sharpness_label.pack(side="left", padx=12)
            ctk.CTkButton(controls, text="Close", command=self.close, fg_color="#2a2a28").pack(side="right")
            ctk.CTkButton(controls, text="📷 Capture receipt", command=self.capture, fg_color=VCU_GOLD,
                          hover_color=VCU_GOLD_DARK, text_color="#000000").pack(side="right", padx=8)
            ctk.CTkLabel(self, text="Tips: lay the receipt flat on a dark surface, fill the frame, avoid glare.",
                         text_color=TEXT_SECONDARY).pack(pady=(0, 8))
            self.protocol("WM_DELETE_WINDOW", self.close)
            self.after(200, self.start_camera)
            self.after(250, self.focus_window)

        def focus_window(self):
            try:
                self.lift()
                self.grab_set()          # keep clicks in this window while it's open
            except tk.TclError:
                pass

        def start_camera(self):
            if self.camera is not None:
                self.camera.release()
            index = int(self.camera_menu.get().split()[-1])
            backend = cv2.CAP_DSHOW if sys.platform.startswith("win") else cv2.CAP_ANY
            self.camera = cv2.VideoCapture(index, backend)
            self.camera.set(cv2.CAP_PROP_FRAME_WIDTH, 1920)       # ask for the best resolution
            self.camera.set(cv2.CAP_PROP_FRAME_HEIGHT, 1080)
            if not self.camera.isOpened():
                self.preview.configure(text=f"Could not open camera {index}. Try another camera number.")
                return
            self.update_frame()

        def update_frame(self):
            if self.camera is None or not self.winfo_exists():
                return
            ok, frame = self.camera.read()
            if ok:
                self.last_frame = frame
                gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
                sharpness = cv2.Laplacian(gray, cv2.CV_64F).var()
                quality = ("good", STATUS_GREEN) if sharpness > 150 else (("OK", STATUS_YELLOW) if sharpness > 60
                                                                          else ("blurry - hold still", STATUS_RED))
                self.sharpness_label.configure(
                    text=f"{frame.shape[1]}x{frame.shape[0]}  ·  sharpness {sharpness:.0f} ({quality[0]})",
                    text_color=quality[1])
                image = Image.fromarray(cv2.cvtColor(frame, cv2.COLOR_BGR2RGB))
                image.thumbnail((860, 600))
                self.preview_image = ctk.CTkImage(light_image=image, dark_image=image, size=image.size)
                self.preview.configure(image=self.preview_image, text="")
            self.after(40, self.update_frame)

        def capture(self):
            if self.last_frame is None:
                return
            folder = dataset_folder(self.app.dataset_key()) / "captures"
            folder.mkdir(exist_ok=True)
            path = folder / f"webcam_{datetime.now():%Y%m%d_%H%M%S}.jpg"
            ok, encoded = cv2.imencode(".jpg", self.last_frame, [cv2.IMWRITE_JPEG_QUALITY, 95])
            if ok:
                path.write_bytes(encoded.tobytes())
                self.close()
                self.app.add_captured_image(path)

        def close(self):
            if self.camera is not None:
                self.camera.release()
                self.camera = None
            try:
                self.grab_release()
            except tk.TclError:
                pass
            self.destroy()

    return RamLedgerApp


# =====================================================================
# SECTION 14 - START THE PROGRAM
# =====================================================================
def main():
    if missing_packages:
        print("Missing packages:", ", ".join(missing_packages))
        print("Install them in PyCharm's terminal:\n  pip install " + " ".join(missing_packages))
        sys.exit(1)
    if ctk is None:
        print("CustomTkinter (or tkinter) is missing. Install it with:\n  pip install customtkinter")
        sys.exit(1)
    DATA_FOLDER.mkdir(parents=True, exist_ok=True)
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("dark-blue")
    app_class = make_app_class()
    app = app_class()
    app.mainloop()


if __name__ == "__main__":
    main()
