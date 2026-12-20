# Ram Ledger 🧾

**ENGR-126 Project 21: Receipt Reader.** Turn photos of receipts into a verified expense tracker.

Ram Ledger reads each receipt **twice with two independent readers**, checks the math in Python, and only saves a receipt as *verified* when everything agrees (or when you've settled the disagreement yourself). Only verified receipts reach the dashboard, reports, Excel export, and chat.

**Everything runs locally.** Ollama and Tesseract both run on your own computer. Your receipt photos are never sent to the internet.

## How it works

| Step | What happens |
|------|--------------|
| **Reader A** | Tesseract OCR, then Python OCR cleanup, then Gemma 4 (text only) turns the text into structured fields |
| **Reader B** | Gemma 4 vision reads the original photo directly. It never sees Reader A's output |
| **Python verification** | Compares both readers, checks totals with `Decimal` (never floats), and checks prices against the printed OCR text |
| **Auto-repair** | Fixes only values the math can prove |
| **Follow-up** | If Python can't settle a value, it asks Gemma a targeted follow-up question |
| **You decide** | If Gemma can't settle it either, you're asked to confirm or correct the value |

Receipts that pass every check (or that you resolve yourself) are saved as **verified**.

## Features

- Import receipts by uploading photos, importing a folder, using an inbox folder, or scanning with your webcam (with a live sharpness meter)
- Run Reader A, Reader B, or both, on selected or all new receipts
- Verification page with green / yellow / red status per field, Gemma follow-up questions, and manual corrections (with undo)
- Duplicate receipt detection
- Dashboard and Reports with spending charts by category and by day
- Spending chat: ask things like "How much did I spend at Walmart?" Gemma interprets the question and Python computes the answer from your verified receipts (falls back to keyword rules if Gemma is unavailable)
- Excel export with **Summary** (charts), **Receipts**, **Items**, and **Audit trail** sheets
- Built-in sample receipts (10 generated test receipts, including a smudged-tax one) so you can try everything without real receipts
- Separate data sets, **Sample data** and **My receipts**, so test data never mixes with real data

Categories: Groceries, Dining, Transportation/Gas, School Supplies, Household, Entertainment, Health/Pharmacy, Other.

## Requirements

- Windows (the Tesseract path detection and "open folder" button are Windows-oriented)
- Python 3.11 or newer
- [Tesseract OCR for Windows](https://github.com/UB-Mannheim/tesseract/wiki) (UB Mannheim installer)
- [Ollama](https://ollama.com) with a Gemma 4 model
- Python packages in `requirements.txt`
- A webcam is optional (only needed for "Scan with webcam")

## Setup

### 1. Install the Python packages

In PyCharm's terminal (with your project interpreter active):

```
pip install -r requirements.txt
```

### 2. Install Tesseract

Install it with the default options. Ram Ledger looks for `tesseract.exe` in these places, in order: the saved path in settings, the `TESSERACT_CMD` environment variable, your system `PATH`, `C:\Program Files\Tesseract-OCR\`, `C:\Program Files (x86)\Tesseract-OCR\`, and `%LOCALAPPDATA%\Programs\Tesseract-OCR\`.

If it can't find it, click **Set Tesseract path...** in the sidebar and pick `tesseract.exe`.

### 3. Install Ollama and pull a Gemma 4 model

```
ollama pull gemma4:12b
```

Make sure Ollama is running (it serves at `http://localhost:11434`). The app picks the first model it finds from this list: `gemma4:12b`, `gemma4:e4b`, `gemma4:26b`, `gemma4:e2b`, `gemma4:latest`. You can switch models from the **Gemma 4 model** dropdown in the sidebar. Smaller models (like `gemma4:e4b`) are faster if `12b` is slow on your machine.

## Running

In PyCharm: right-click `ram_ledger.py` and choose **Run 'ram_ledger'**.

Or from a terminal in the project folder:

```
python ram_ledger.py
```

If any required package is missing, the program tells you exactly which one to install.

## Quick start

1. Check the sidebar: **Ollama** and **Tesseract** should both show as ready (use **Re-check tools** after installing).
2. Go to **Import** and click **Load sample receipts**.
3. Click **Read + verify ALL new receipts** (the first run can take a while because Gemma has to load).
4. On **Verification**, resolve any yellow or red items, then click **Save as verified ✓**.
5. Look at **Dashboard** and **Reports**, ask questions on **Chat**, or click **Export to Excel**.
6. Switch the **Data set** dropdown to **My receipts** to use real receipt photos.

**Tips for good photos:** lay the receipt flat on a dark surface, fill the frame, avoid glare, and hold still until the sharpness meter says "good".

## Where your data is stored

Everything is created next to `ram_ledger.py`:

```
ram_ledger_data/
  settings.json            model choice and Tesseract path
  sample/                  "Sample data" data set
  real/                    "My receipts" data set
    images/                copies of imported receipt photos
    inbox/                 drop photos here, then click "Import inbox folder"
    captures/              webcam captures
    ledger.json            all receipts and their verification results
    RamLedger_Expenses.xlsx   the Excel export
sample_receipts/           generated test receipt images + answer_key.json
```

Supported image types: `.jpg`, `.jpeg`, `.png`, `.bmp`, `.tif`, `.tiff`, `.webp`.

## Troubleshooting

| Problem | Fix |
|---------|-----|
| "Missing packages: ..." on launch | Run `pip install -r requirements.txt` in the same interpreter PyCharm uses |
| `Tesseract: not found` in sidebar | Install Tesseract, then **Set Tesseract path...** and pick `tesseract.exe` |
| `Ollama: not running` / no models listed | Start Ollama, run `ollama pull gemma4:12b`, then **Re-check tools** |
| Reading is very slow | Pick a smaller Gemma 4 model in the sidebar dropdown; the first call also loads the model |
| Webcam won't open | Choose another camera number in the webcam window (Camera 0, 1, 2) and close other apps using the camera |
| Receipt keeps landing in "needs review" | Retake the photo (flat, sharp, no glare) or enter the value yourself on the Verification page |
