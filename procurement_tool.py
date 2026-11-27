"""
Procurement Automation Tool
Automates:
1. Formatting procurement HTML/THML files
2. OCR and metadata extraction from scanned RFQ PDF files
3. Adding new procurement entries with Google Drive links into the HTML table
"""

import os
import sys
import re
import json
import argparse
import subprocess
from datetime import datetime

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None


def clean_path(path: str) -> str:
    """Strip whitespace and surrounding single or double quotes from file paths."""
    if not path:
        return ""
    p = path.strip()
    p = p.strip('"\'').strip()
    return p


def clean_url(url: str) -> str:
    """Strip whitespace and surrounding quotes from URLs."""
    if not url:
        return ""
    return url.strip().strip('"\'').strip()


def run_win_ocr(image_path: str) -> str:
    """Run Windows built-in WinRT OCR on an image file."""
    ps_script = f"""
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }})[0]
    function Await($asyncOp, $type) {{
        $asTask = $asTaskGeneric.MakeGenericMethod($type)
        $netTask = $asTask.Invoke($null, @($asyncOp))
        $netTask.Wait(-1) | Out-Null
        return $netTask.Result
    }}
    [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime] | Out-Null
    [Windows.Media.Ocr.OcrEngine, Windows.Foundation.UniversalApiContract, ContentType = WindowsRuntime] | Out-Null
    [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null

    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync('{image_path}')) ([Windows.Storage.StorageFile])
    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    ($result.Lines | ForEach-Object {{ $_.Text }}) -join "`n"
    """
    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if res.returncode != 0:
        raise RuntimeError(f"OCR error: {res.stderr}")
    return res.stdout.strip()


def extract_text_from_pdf(pdf_path: str, dpi: int = 150) -> dict[int, str]:
    """Extract text from key pages of PDF (Page 1, Page 2, and Last Page for signature box)."""
    if not fitz:
        raise RuntimeError("PyMuPDF (fitz) is required. Install via: pip install pymupdf")

    pdf_path = clean_path(pdf_path)
    if not os.path.exists(pdf_path):
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")

    doc = fitz.open(pdf_path)
    pages_to_ocr = [0]
    if len(doc) > 1:
        pages_to_ocr.append(1)
    if len(doc) > 2:
        pages_to_ocr.append(len(doc) - 1)  # Always check the last page for signature / BAC / PR

    page_texts: dict[int, str] = {}
    tmp_images = []

    try:
        for pno in pages_to_ocr:
            page = doc[pno]
            # Check for selectable text first
            text = page.get_text().strip()
            if len(text) > 80:
                page_texts[pno + 1] = text
                continue

            # Scanned page: render image and run OCR
            pix = page.get_pixmap(dpi=dpi)
            tmp_path = os.path.join(os.path.dirname(os.path.abspath(pdf_path)), f"_ocr_tmp_{pno}.png")
            pix.save(tmp_path)
            tmp_images.append(tmp_path)

            ocr_text = run_win_ocr(tmp_path)
            page_texts[pno + 1] = ocr_text
    finally:
        for p in tmp_images:
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

    return page_texts


def parse_procurement_details(pdf_path: str) -> dict:
    """Parse RFQ PDF pages into structured procurement fields."""
    pdf_path = clean_path(pdf_path)
    page_texts = extract_text_from_pdf(pdf_path)
    p1 = page_texts.get(1, "")
    p2 = page_texts.get(2, "")
    last_pno = max(page_texts.keys()) if page_texts else 1
    plast = page_texts.get(last_pno, "")
    combined = "\n".join(page_texts.values())

    data = {
        "quotation_no": "",
        "bac_res_no": "",
        "pr_no": "",
        "purpose": "",
        "abc": "",
        "mode": "NP-SVP",
        "fund_source": "",
        "delivery_period": "60 Calendar Days",
        "date_posted": "",
        "deadline": "",
        "pdf_filename": os.path.basename(pdf_path),
    }

    # 1. Quotation No.
    m_quot = re.search(r'(?:Reference\s*No\.?|Quotation\s*No\.?|RFQ\s*No\.?)[^\w]*(CLA-[A-Z0-9-]+)', combined, re.IGNORECASE)
    if m_quot:
        data["quotation_no"] = m_quot.group(1).strip()
    else:
        m_fn = re.search(r'(CLA-[A-Z0-9-]+)', os.path.basename(pdf_path))
        if m_fn:
            data["quotation_no"] = m_fn.group(1).strip()

    # 2. BAC RES No. (Search last page signature block first, then combined)
    m_bac = re.search(r'BAC\s*RES[^\n\r\d]*(\d{3}[-\s]?\d{2}[-\s]?\w+)', plast + "\n" + combined, re.IGNORECASE)
    if m_bac:
        bac = m_bac.group(1).strip().replace(" ", "-")
        bac = re.sub(r'^(\d{3})(\d{2})-(\w+)$', r'\1-\2-\3', bac)
        bac = re.sub(r'^(\d{3})-(\d{2})(\w+)$', r'\1-\2-\3', bac)
        data["bac_res_no"] = bac

    # 3. PR No. (Search last page first, then combined)
    m_pr = re.search(r'PR\s*(?:No\.?)?[^\w]*([0-9]{4}[-\s]?[0-9]{2,4}[-\s]?[0-9]{1,3})', plast + "\n" + combined, re.IGNORECASE)
    if not m_pr:
        m_pr = re.search(r'BAC\s*RES.*?[\r\n]+\s*(?:NO[:\.\s]*)?([0-9]{4}[-\s]?[0-9]{2,4}[-\s]?[0-9]{1,3})', plast + "\n" + combined, re.IGNORECASE | re.DOTALL)
    if m_pr:
        pr = m_pr.group(1).strip().replace(" ", "-")
        if re.match(r'^\d{4}-\d{4}$', pr):  # e.g. 2026-8205 -> 2026-82-05
            pr = pr[:7] + '-' + pr[7:]
        elif re.match(r'^\d{4}-\d{3}$', pr):  # e.g. 2026-810 -> 2026-81-08
            pr = pr[:7] + '-0' + pr[7:]
        elif re.match(r'^\d{6}-\d+$', pr):
            pr = pr[:4] + '-' + pr[4:]
        data["pr_no"] = pr

    # 4. Purpose / Specification / Description (Prefer Project Name from Page 2)
    m_p2 = re.search(r'(?:Project|Pr[\*\w]*)\s*Name:\s*(.+?)(?=\s+The\s+(?:Manager|Name|Business)|\s+Ple[^\s]*\s+(?:quote|mnte|lowest|price|your)|\s*$)', p2, re.IGNORECASE | re.DOTALL)
    if m_p2:
        raw = " ".join(m_p2.group(1).split()).strip()
        # strip any trailing instructions paragraph if it leaked through
        raw = re.split(r'\s+Ple[^\s]*\s+(?:quote|mnte|lowest|price|your)', raw, flags=re.IGNORECASE)[0].strip()
        raw = raw.replace("Ro«f", "Room").replace("Sadem Pgsonal Acci&m Inswarxe", "Student Personal Accident Insurance")
        if raw.startswith("the use of"):
            raw = "For " + raw
        data["purpose"] = raw

    # If Page 1 contains a cleaner title (e.g. for University Library)
    if "University Library" in p1:
        m_lib = re.search(r'For\s+the\s+use\s+of\s+University\s+Library[^\n\r\(\)]*(?:\([^\)]+\))?', p1, re.IGNORECASE)
        if m_lib:
            data["purpose"] = " ".join(m_lib.group(0).split()).strip()

    if not data["purpose"] or len(data["purpose"]) < 5:
        m_purpose = re.search(r'Specification\s*[/\[]?\s*Description\s*(.+?)\s+Budget\s+for', p1, re.IGNORECASE | re.DOTALL)
        if m_purpose:
            p = " ".join(m_purpose.group(1).split()).strip()
            p = re.sub(r'Please see the details.*?(?:RFQ\.?|$)', '', p, flags=re.IGNORECASE).strip()
            data["purpose"] = p
        else:
            # Fallback for layout where budget is embedded (like 0367)
            m_p_alt = re.search(r'attached\s*(?:Student[^\n\r]+?Insurance|For\s+the\s+use[^\n\r]+?Requirement\))', p1, re.IGNORECASE)
            if m_p_alt:
                raw_alt = m_p_alt.group(0)
                raw_alt = re.sub(r'attached\s*', '', raw_alt, flags=re.IGNORECASE)
                raw_alt = re.sub(r'[\d\.,]+', '', raw_alt)
                data["purpose"] = " ".join(raw_alt.split()).strip()

    # Balance unmatched opening parenthesis in purpose if needed
    if data["purpose"].count("(") > data["purpose"].count(")"):
        data["purpose"] += ")"

    # 5. ABC
    m_abc = re.search(r'Budget\s+for.*?(?:Contract|of)?\s*([0-9]{1,3}(?:[,\.][0-9]{3})+(?:\.[0-9]{2})?)', p1, re.IGNORECASE | re.DOTALL)
    if not m_abc:
        m_abc = re.search(r'APPROVED\s+UNIT\s+COST\s*\(Php\)\s*([0-9]{1,3}(?:[,\.][0-9]{3})+(?:\.[0-9]{2})?)', p2, re.IGNORECASE)
    if m_abc:
        raw = m_abc.group(1).replace('.', ',')
        parts = raw.split(',')
        last = parts[-1]
        num = ','.join(parts[:-1]) + '.' + last
        data["abc"] = f"PHP {num}"

    # 6. Mode of Procurement
    if re.search(r'Small\s*Value\s*Procurement', combined, re.IGNORECASE):
        data["mode"] = "NP-SVP"

    # 7. Delivery Period
    m_deliv = re.search(r'DELIVERY\s*PERIOD\s*OF\s*(\d+\s*CALENDAR\s*DAYS?)', combined, re.IGNORECASE)
    if m_deliv:
        deliv = m_deliv.group(1).strip().title()
        if deliv.endswith("Day"):
            deliv += "s"
        data["delivery_period"] = deliv

    # 8. Date Posted
    m_date = re.search(r'Date:\s*([A-Za-z]+)\s+([0-9IClOo]{1,2}),\s*(\d{4})', p2)
    if m_date:
        month = m_date.group(1)
        day = m_date.group(2).replace('I', '1').replace('l', '1').replace('O', '0').replace('o', '0')
        year = m_date.group(3)
        data["date_posted"] = f"{month} {day}, {year}"
    else:
        m_d_fallback = re.search(r'Date:\s*([0-9]{1,2}),\s*(\d{4})', p2)
        if m_d_fallback:
            day = m_d_fallback.group(1)
            year = m_d_fallback.group(2)
            m_month = re.search(r'(November|October|December|January)\s+\d{1,2}', p1, re.IGNORECASE)
            month = m_month.group(1).title() if m_month else "November"
            data["date_posted"] = f"{month} {day}, {year}"

    # 9. Quotation Period Until (Deadline)
    m_dead = re.search(
        r'(?:not\s*later\s*than|deadline[^\n]*is\s*on)[^\w\n]*\s*(?:(?:Wednesday|Monday|Tuesday|Thursday|Friday|Saturday|Sunday)[^\w\n]*)?\s*([A-Za-z]+[^\w\n]*\d{1,2}[^\w\n]*\d{4}(?:[^\w\n]*at[^\w\n]*)?\d{1,2}[:.]?\d{2}\s*(?:noon|NN|AM|PM)?)',
        combined,
        re.IGNORECASE,
    )
    if not m_dead:
        m_dead = re.search(
            r'(?:Wednesday|Monday|Tuesday|Thursday|Friday|Saturday|Sunday)[^\w\n]*\s*([A-Za-z]+[^\w\n]*\d{1,2}[^\w\n]*\d{4}(?:[^\w\n]*at[^\w\n]*)?\d{1,2}[:.]?\d{2}\s*(?:noon|NN|AM|PM)?)',
            combined,
            re.IGNORECASE,
        )
    if m_dead:
        dead = m_dead.group(1).strip()
        dead = re.sub(r'[^\w\s:]', ' ', dead)
        dead = re.sub(r'\s+', ' ', dead).strip()
        # Format "Month DD YYYY at HHMM noon" -> "Month DD, YYYY HH:MM NN"
        m_fmt = re.search(r'([A-Za-z]+)\s+(\d{1,2})\s+(\d{4})\s*(?:at)?\s*(\d{1,2})[:.]?(\d{2})?\s*(noon|NN|AM|PM)?', dead, re.IGNORECASE)
        if m_fmt:
            mo = m_fmt.group(1).title()
            da = m_fmt.group(2)
            yr = m_fmt.group(3)
            hr = m_fmt.group(4)
            mi = m_fmt.group(5) or "00"
            nn = m_fmt.group(6) or "NN"
            if nn.lower() == "noon":
                nn = "NN"
            dead = f"{mo} {da}, {yr} {hr}:{mi} {nn.upper()}"
        data["deadline"] = dead

    return data


def format_html_file(html_path: str) -> bool:
    """Format HTML file using Prettier if available."""
    html_path = clean_path(html_path)
    if not os.path.exists(html_path):
        print(f"Error: HTML file not found: {html_path}")
        return False
    try:
        res = subprocess.run(
            [
                "npx.cmd" if os.name == "nt" else "npx",
                "prettier",
                "--parser",
                "html",
                "--html-whitespace-sensitivity",
                "ignore",
                "--print-width",
                "120",
                "--write",
                html_path,
            ],
            capture_output=True,
            text=True,
            shell=(os.name == "nt"),
        )
        if res.returncode == 0:
            print(f"Prettier successfully formatted: {html_path}")
            return True
        else:
            print(f"Prettier warning/error: {res.stderr}")
    except FileNotFoundError:
        print("Note: npx/prettier not found. Preserving current indentation.")
    return False


def build_table_row(details: dict, download_link: str) -> str:
    """Generate a clean HTML <tr> row from details."""
    pdf_fn = details.get("pdf_filename", f"{details['quotation_no']}.pdf")
    return f"""          <tr>
            <td><strong>{details['quotation_no']}</strong></td>
            <td><strong>{details['bac_res_no']}</strong></td>
            <td><strong>{details['pr_no']}</strong></td>
            <td><strong>{details['purpose']}</strong></td>
            <td>{details['abc']}</td>
            <td>{details['mode']}</td>
            <td>{details['fund_source']}</td>
            <td>{details['delivery_period']}</td>
            <td>{details['date_posted']}</td>
            <td>{details['deadline']}</td>
            <td>
              <a
                title='Download Share "{pdf_fn}"'
                href="{download_link}"
                target="_blank"
                rel="noopener"
              >
                Download
              </a>
            </td>
          </tr>"""


def insert_row_into_html(html_path: str, row_html: str, date_posted: str) -> bool:
    """Insert a table row into the correct Year and Month section."""
    html_path = clean_path(html_path)
    if not os.path.exists(html_path):
        print(f"Error: HTML file not found: {html_path}")
        return False

    with open(html_path, "r", encoding="utf-8") as f:
        content = f.read()

    # Determine Year and Month from date_posted (e.g. 'November 10, 2026')
    try:
        parts = date_posted.replace(",", "").split()
        month_name = parts[0]
        year_str = parts[-1]
    except Exception:
        now = datetime.now()
        month_name = now.strftime("%B")
        year_str = str(now.year)

    year_pattern = rf"<h3>\s*{year_str}\s*</h3>"
    m_year = re.search(year_pattern, content)
    if not m_year:
        print(f"Year section {year_str} not found in {html_path}.")
        return False

    # Look for Month section under that Year
    month_pattern = rf"<h4>\s*{month_name}\s*</h4>\s*<div[^>]*>\s*<table[^>]*>\s*<thead>\s*<tr>\s*<th[^>]*>.*?</tr>"
    m_month = re.search(month_pattern, content[m_year.start():], re.DOTALL | re.IGNORECASE)

    if m_month:
        insert_pos = m_year.start() + m_month.end()
        new_content = content[:insert_pos] + "\n" + row_html + content[insert_pos:]
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(new_content)
        print(f"Successfully inserted row into {year_str} > {month_name}.")
        return True
    else:
        print(f"Month section {month_name} not found under {year_str}.")
        return False


def main():
    parser = argparse.ArgumentParser(description="Procurement Table Automation Tool")
    subparsers = parser.add_subparsers(dest="command", help="Command to run")

    # format command
    fmt_parser = subparsers.add_parser("format", help="Format HTML/THML file")
    fmt_parser.add_argument("file", nargs="?", default="11122026.thml", help="Path to HTML/THML file")

    # parse command
    parse_parser = subparsers.add_parser("parse", help="Parse and OCR an RFQ PDF file")
    parse_parser.add_argument("pdf", help="Path to RFQ PDF file")

    # add command
    add_parser = subparsers.add_parser("add", help="Parse PDF and add entry to HTML file")
    add_parser.add_argument("pdf", help="Path to RFQ PDF file")
    add_parser.add_argument("--link", required=True, help="Google Drive or direct download URL")
    add_parser.add_argument("--html", default="11122026.thml", help="Path to HTML file to update")

    # interactive command
    subparsers.add_parser("interactive", help="Run interactive guided prompt")

    args = parser.parse_args()

    if args.command == "format":
        format_html_file(clean_path(args.file))

    elif args.command == "parse":
        pdf_path = clean_path(args.pdf)
        if not os.path.exists(pdf_path):
            print(f"Error: PDF file not found: {pdf_path}")
            return
        data = parse_procurement_details(pdf_path)
        print("\n--- Extracted Procurement Details ---")
        for k, v in data.items():
            print(f"  {k:18}: {v}")
        print("-------------------------------------\n")

    elif args.command == "add":
        pdf_path = clean_path(args.pdf)
        html_path = clean_path(args.html)
        link = clean_url(args.link)

        if not os.path.exists(pdf_path):
            print(f"Error: PDF file not found: {pdf_path}")
            return
        if not os.path.exists(html_path):
            print(f"Error: HTML file not found: {html_path}")
            return

        print(f"Reading and analyzing {pdf_path}...")
        details = parse_procurement_details(pdf_path)
        print("\nExtracted Details:")
        for k, v in details.items():
            print(f"  {k:18}: {v}")
        row = build_table_row(details, link)
        ok = insert_row_into_html(html_path, row, details["date_posted"])
        if ok:
            format_html_file(html_path)
            print("\nDone! Entry successfully added and file formatted.")

    elif args.command == "interactive" or not args.command:
        print("=== Procurement Automation Tool ===")
        print("1. Format HTML file")
        print("2. Parse / OCR an RFQ PDF file")
        print("3. Add a new PDF + Google Drive link to HTML")
        choice = input("Select an option (1-3): ").strip()

        if choice == "1":
            raw_html = input("Enter path to HTML file [default: 11122026.thml]: ").strip()
            html_f = clean_path(raw_html) if raw_html else "11122026.thml"
            format_html_file(html_f)

        elif choice == "2":
            while True:
                raw_pdf = input("Enter path to PDF file: ").strip()
                pdf_f = clean_path(raw_pdf)
                if not pdf_f:
                    print("Cancelled.")
                    return
                if os.path.exists(pdf_f):
                    break
                print(f"Error: File not found at '{pdf_f}'. Please try again or press Enter to cancel.")

            data = parse_procurement_details(pdf_f)
            print("\n--- Extracted Procurement Details ---")
            for k, v in data.items():
                print(f"  {k:18}: {v}")
            print("-------------------------------------\n")

        elif choice == "3":
            while True:
                raw_pdf = input("Enter path to PDF file: ").strip()
                pdf_f = clean_path(raw_pdf)
                if not pdf_f:
                    print("Cancelled.")
                    return
                if os.path.exists(pdf_f):
                    break
                print(f"Error: File not found at '{pdf_f}'. Please try again or press Enter to cancel.")

            link = clean_url(input("Enter Google Drive download link: "))

            while True:
                raw_html = input("Enter path to HTML file [default: 11122026.thml]: ").strip()
                html_f = clean_path(raw_html) if raw_html else "11122026.thml"
                if os.path.exists(html_f):
                    break
                print(f"Error: HTML file not found at '{html_f}'. Please try again.")

            print(f"\nAnalyzing '{pdf_f}' via OCR...")
            details = parse_procurement_details(pdf_f)
            print("\n--- Extracted Details ---")
            for k, v in details.items():
                print(f"  {k:18}: {v}")

            action = input("\nAction: [Y] Insert into HTML | [E] Edit fields | [N] Cancel (default: Y): ").strip().lower()
            if action in ("e", "edit"):
                print("\nPress Enter to keep current value, or type new value:")
                editable_fields = [
                    "quotation_no",
                    "bac_res_no",
                    "pr_no",
                    "purpose",
                    "abc",
                    "mode",
                    "fund_source",
                    "delivery_period",
                    "date_posted",
                    "deadline",
                ]
                for f_key in editable_fields:
                    val = input(f"  {f_key} [{details.get(f_key, '')}]: ").strip()
                    if val:
                        details[f_key] = val
                action = "y"

            if action in ("", "y", "yes"):
                row = build_table_row(details, link)
                if insert_row_into_html(html_f, row, details["date_posted"]):
                    format_html_file(html_f)
                    print("\nSuccessfully added entry and formatted file!")
            else:
                print("Cancelled. No changes made.")


if __name__ == "__main__":
    main()
