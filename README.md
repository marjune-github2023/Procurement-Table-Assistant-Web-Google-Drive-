# Procurement Automation Tool

A complete automation tool for processing USTP RFQ (Request for Quotation) procurement documents, extracting metadata from scanned PDF files using OCR, and updating/formatting the procurement HTML tables.

---

## Features

1. **Automatic OCR & Field Extraction**:
   - Converts scanned PDF pages to images via PyMuPDF (`fitz`).
   - Uses Windows built-in WinRT OCR (`Windows.Media.Ocr.OcrEngine`) for fast, local text extraction without needing external Tesseract installations.
   - Automatically extracts:
     - Quotation No. / Reference No.
     - BAC Resolution No.
     - PR No. (Purchase Request No.)
     - Purpose / Project Description
     - Approved Budget for the Contract (ABC)
     - Mode of Procurement (NP-SVP)
     - Delivery Period
     - Date Posted
     - Quotation Deadline (Quotation Period Until)

2. **HTML Table Insertion**:
   - Automatically identifies the correct Year (`<h3>`) and Month (`<h4>`) section.
   - Formats and inserts the new `<tr>` row in reverse-chronological order right below the table headers.
   - Links the Google Drive download URL with the proper tooltip title.

3. **HTML Code Formatting**:
   - Formats the `.thml` / `.html` table using Prettier with:
     - 2-space hierarchical indentation.
     - Line length wrapped at 120 characters (`--print-width 120`).
     - Preserved inline tags and clean table structure (`--html-whitespace-sensitivity ignore`).

---

## User Interfaces (Paste Paths & Links)

You now have two graphical interfaces where you can simply paste paths and links without typing any commands:

### 1. Windows Desktop App (Recommended)
Double-click:
```
launch_gui.bat
```
*(or run `pythonw app_gui.py`)*

**Features:**
- **Single Entry Tab**: Paste the PDF path (or click "Browse...") and paste the Google Drive link.
- Click **"🔍 Extract Fields via OCR"**: Instantly scans the document and populates all fields.
- Review or adjust any field right in the form.
- Click **"✔ Add to HTML Table & Format"**: Inserts the row into `11122026.thml` and formats it with Prettier.
- **Batch Paste Tab**: Paste multiple lines in the format `C:\path\to\file.pdf | https://drive.google.com/...` and process them all in one click!

---

### 2. Browser / Web Interface
Double-click:
```
launch_web.bat
```
*(or run `python app_web.py`)*

**Features:**
- Automatically opens in your browser at `http://localhost:5000`.
- Clean web dashboard where you can paste paths and links.
- Real-time OCR field preview and editing.
- Batch paste mode and one-click table formatting.

---

## Command-Line & Batch Usage

### Interactive Terminal Prompt:
Double-click `procurement_tool.bat` or run:
```cmd
python procurement_tool.py interactive
```
Follow the on-screen prompts:
- Option 1: Format HTML file
- Option 2: Inspect / Parse a PDF file
- Option 3: Add a new PDF and Google Drive link directly into the HTML table

---

### 2. Command-Line Usage

#### A. Add a new procurement entry from PDF and link:
```cmd
python procurement_tool.py add "11122026\CLA-NP-SVP-2026-0357.pdf" --link "https://drive.google.com/file/d/.../view?usp=sharing"
```
*(Optionally specify a different HTML file using `--html filename.thml`)*

#### B. Inspect / OCR a PDF without modifying HTML:
```cmd
python procurement_tool.py parse "11122026\CLA-NP-SVP-2026-0355.pdf"
```

#### C. Format an HTML file:
```cmd
python procurement_tool.py format 11122026.thml
```

---

## Dependencies

- **Python 3.10+** (already installed)
- **PyMuPDF (`fitz`)**:
  ```cmd
  pip install pymupdf
  ```
- **Windows 10 / 11**: Provides the built-in Windows Media OCR engine (no configuration needed).
- **Node.js & Prettier** (optional, for code formatting):
  ```cmd
  npx prettier --version
  ```

---

## File Structure

- `procurement_tool.py`: Main Python script containing all extraction, parsing, insertion, and formatting logic.
- `procurement_tool.bat`: Convenient launcher for Windows.
- `11122026.thml`: The procurement HTML table file.
- `11122026/`: Directory containing source PDF RFQ files.
