"""
Procurement Automation - Web Interface (Flask)
A clean, responsive browser UI to paste PDF paths and Google Drive links,
preview OCR results, edit fields, and insert them into the HTML table.
"""

import os
import sys
import webbrowser
from threading import Timer
from flask import Flask, request, jsonify, render_template_string

# Ensure script directory is in sys.path
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from procurement_tool import (
    clean_path,
    clean_url,
    parse_procurement_details,
    build_table_row,
    insert_row_into_html,
    format_html_file,
)

app = Flask(__name__)
DEFAULT_HTML = os.path.join(SCRIPT_DIR, "11122026.thml")

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Procurement Table Assistant</title>
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css" rel="stylesheet">
  <style>
    body { background-color: #f8fafc; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
    .card { border-radius: 10px; border: 1px solid #e2e8f0; box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); }
    .btn-primary { background-color: #2b6cb0; border-color: #2b6cb0; }
    .btn-primary:hover { background-color: #2c5282; border-color: #2c5282; }
    .btn-success { background-color: #2f855a; border-color: #2f855a; }
    .btn-success:hover { background-color: #22543d; border-color: #22543d; }
    .nav-tabs .nav-link.active { font-weight: bold; border-bottom: 3px solid #2b6cb0; }
    .form-label { font-weight: 600; color: #2d3748; }
  </style>
</head>
<body class="py-4">
<div class="container" style="max-width: 900px;">
  <div class="d-flex justify-content-between align-items-center mb-4">
    <div>
      <h3 class="mb-0 text-dark fw-bold">Procurement Table Assistant</h3>
      <small class="text-muted">Extract from scanned RFQ PDFs and update HTML procurement tables</small>
    </div>
    <button class="btn btn-outline-secondary btn-sm" onclick="formatTable()">⚡ Format HTML Table</button>
  </div>

  <div class="card mb-4">
    <div class="card-header bg-white pb-0">
      <ul class="nav nav-tabs card-header-tabs" id="myTab" role="tablist">
        <li class="nav-item">
          <button class="nav-link active" id="single-tab" data-bs-toggle="tab" data-bs-target="#single" type="button">Single Entry</button>
        </li>
        <li class="nav-item">
          <button class="nav-link" id="batch-tab" data-bs-toggle="tab" data-bs-target="#batch" type="button">Batch Paste Mode</button>
        </li>
      </ul>
    </div>
    <div class="card-body p-4 tab-content">
      
      <!-- TAB 1: Single Entry -->
      <div class="tab-pane fade show active" id="single">
        <div class="mb-3">
          <label class="form-label">Target HTML File:</label>
          <input type="text" class="form-control form-control-sm" id="html_path" value="{{ default_html }}">
        </div>

        <div class="row g-3 mb-3">
          <div class="col-md-7">
            <label class="form-label">PDF File Path (copy & paste here):</label>
            <input type="text" class="form-control" id="pdf_path" placeholder='e.g. "C:\\Users\\...\\CLA-SVP-2026-0374.pdf"'>
          </div>
          <div class="col-md-5">
            <label class="form-label">Google Drive Download Link:</label>
            <input type="text" class="form-control" id="drive_link" placeholder="https://drive.google.com/file/d/...">
          </div>
        </div>

        <button class="btn btn-primary w-100 py-2 mb-4" id="btn_scan" onclick="scanPDF()">
          🔍 Scan & Extract Fields from PDF (OCR)
        </button>

        <div id="loading" class="text-center py-3 d-none">
          <div class="spinner-border text-primary" role="status"></div>
          <p class="mt-2 text-muted">Running WinRT OCR on PDF pages, please wait...</p>
        </div>

        <!-- Editable Form -->
        <div id="form_section" class="border rounded p-3 bg-light d-none">
          <h5 class="fw-bold mb-3 text-secondary">Review & Confirm Extracted Fields:</h5>
          <div class="row g-2 mb-2">
            <div class="col-md-4">
              <label class="form-label small">Quotation No.</label>
              <input type="text" class="form-control form-control-sm" id="f_quot">
            </div>
            <div class="col-md-4">
              <label class="form-label small">BAC RES. No.</label>
              <input type="text" class="form-control form-control-sm" id="f_bac">
            </div>
            <div class="col-md-4">
              <label class="form-label small">PR No.</label>
              <input type="text" class="form-control form-control-sm" id="f_pr">
            </div>
          </div>

          <div class="row g-2 mb-2">
            <div class="col-md-4">
              <label class="form-label small">Approved Budget (ABC)</label>
              <input type="text" class="form-control form-control-sm" id="f_abc">
            </div>
            <div class="col-md-4">
              <label class="form-label small">Mode of Procurement</label>
              <input type="text" class="form-control form-control-sm" id="f_mode" value="NP-SVP">
            </div>
            <div class="col-md-4">
              <label class="form-label small">Delivery Period</label>
              <input type="text" class="form-control form-control-sm" id="f_delivery" value="60 Calendar Days">
            </div>
          </div>

          <div class="row g-2 mb-2">
            <div class="col-md-6">
              <label class="form-label small">Date Posted</label>
              <input type="text" class="form-control form-control-sm" id="f_date">
            </div>
            <div class="col-md-6">
              <label class="form-label small">Quotation Period Until (Deadline)</label>
              <input type="text" class="form-control form-control-sm" id="f_deadline">
            </div>
          </div>

          <div class="mb-3">
            <label class="form-label small">Purpose / Project Description</label>
            <textarea class="form-control form-control-sm" id="f_purpose" rows="2"></textarea>
          </div>

          <button class="btn btn-success w-100 py-2 fw-bold" onclick="insertEntry()">
            ✔ Add to HTML Table & Format with Prettier
          </button>
        </div>
      </div>

      <!-- TAB 2: Batch Paste -->
      <div class="tab-pane fade" id="batch">
        <label class="form-label">Paste Multiple Paths & Links (one pair per line):</label>
        <p class="small text-muted mb-2">Format: <code>&lt;PDF Path&gt; | &lt;Google Drive Link&gt;</code> (or separated by tab / spaces)</p>
        <textarea class="form-control font-monospace mb-3" id="batch_lines" rows="10" placeholder="C:\\path\\to\\CLA-SVP-2026-0374.pdf | https://drive.google.com/file/d/1u0h3.../view?usp=sharing&#10;C:\\path\\to\\CLA-SVP-2026-0373.pdf | https://drive.google.com/file/d/1PZme.../view?usp=sharing"></textarea>
        <button class="btn btn-success w-100 py-2 fw-bold" id="btn_batch" onclick="processBatch()">
          ⚡ Process All Entries & Insert into HTML Table
        </button>
        <div id="batch_loading" class="text-center py-3 d-none">
          <div class="spinner-border text-success" role="status"></div>
          <p class="mt-2 text-muted" id="batch_status">Processing batch items...</p>
        </div>
      </div>

    </div>
  </div>

  <div id="alert_box" class="alert d-none"></div>
</div>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
<script>
  let currentDetails = {};

  function showAlert(msg, isSuccess = true) {
    const box = document.getElementById('alert_box');
    box.className = 'alert ' + (isSuccess ? 'alert-success' : 'alert-danger');
    box.innerText = msg;
    box.classList.remove('d-none');
    window.scrollTo({ top: document.body.scrollHeight, behavior: 'smooth' });
  }

  async function scanPDF() {
    const pdfPath = document.getElementById('pdf_path').value.trim();
    if (!pdfPath) {
      alert('Please enter or paste the PDF file path.');
      return;
    }

    document.getElementById('loading').classList.remove('d-none');
    document.getElementById('form_section').classList.add('d-none');
    document.getElementById('btn_scan').disabled = true;

    try {
      const res = await fetch('/api/parse', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pdf_path: pdfPath })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'OCR failed');

      currentDetails = data;
      document.getElementById('f_quot').value = data.quotation_no || '';
      document.getElementById('f_bac').value = data.bac_res_no || '';
      document.getElementById('f_pr').value = data.pr_no || '';
      document.getElementById('f_abc').value = data.abc || '';
      document.getElementById('f_mode').value = data.mode || 'NP-SVP';
      document.getElementById('f_delivery').value = data.delivery_period || '60 Calendar Days';
      document.getElementById('f_date').value = data.date_posted || '';
      document.getElementById('f_deadline').value = data.deadline || '';
      document.getElementById('f_purpose').value = data.purpose || '';

      document.getElementById('form_section').classList.remove('d-none');
    } catch (e) {
      showAlert(e.message, false);
    } finally {
      document.getElementById('loading').classList.add('d-none');
      document.getElementById('btn_scan').disabled = false;
    }
  }

  async function insertEntry() {
    const htmlPath = document.getElementById('html_path').value.trim();
    const link = document.getElementById('drive_link').value.trim();

    const details = {
      ...currentDetails,
      quotation_no: document.getElementById('f_quot').value.trim(),
      bac_res_no: document.getElementById('f_bac').value.trim(),
      pr_no: document.getElementById('f_pr').value.trim(),
      abc: document.getElementById('f_abc').value.trim(),
      mode: document.getElementById('f_mode').value.trim(),
      delivery_period: document.getElementById('f_delivery').value.trim(),
      date_posted: document.getElementById('f_date').value.trim(),
      deadline: document.getElementById('f_deadline').value.trim(),
      purpose: document.getElementById('f_purpose').value.trim(),
    };

    try {
      const res = await fetch('/api/insert', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ html_path: htmlPath, details: details, link: link })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Insertion failed');

      showAlert('Success! ' + details.quotation_no + ' has been added to the HTML table and formatted with Prettier.', true);
      document.getElementById('form_section').classList.add('d-none');
      document.getElementById('pdf_path').value = '';
      document.getElementById('drive_link').value = '';
    } catch (e) {
      showAlert(e.message, false);
    }
  }

  async function formatTable() {
    const htmlPath = document.getElementById('html_path').value.trim();
    try {
      const res = await fetch('/api/format', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ html_path: htmlPath })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Formatting failed');
      showAlert('HTML table formatted successfully with Prettier!', true);
    } catch (e) {
      showAlert(e.message, false);
    }
  }

  async function processBatch() {
    const lines = document.getElementById('batch_lines').value.trim();
    const htmlPath = document.getElementById('html_path').value.trim();
    if (!lines) {
      alert('Please paste at least one line with PDF path and link.');
      return;
    }

    document.getElementById('btn_batch').disabled = true;
    document.getElementById('batch_loading').classList.remove('d-none');

    try {
      const res = await fetch('/api/batch', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ html_path: htmlPath, lines: lines })
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || 'Batch processing failed');
      showAlert(`Batch Completed! Added ${data.success_count} entries to HTML table and formatted with Prettier.`, true);
      document.getElementById('batch_lines').value = '';
    } catch (e) {
      showAlert(e.message, false);
    } finally {
      document.getElementById('btn_batch').disabled = false;
      document.getElementById('batch_loading').classList.add('d-none');
    }
  }
</script>
</body>
</html>
"""


@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE, default_html=DEFAULT_HTML)


@app.route("/api/parse", methods=["POST"])
def api_parse():
    data = request.get_json() or {}
    pdf_p = clean_path(data.get("pdf_path", ""))
    if not pdf_p or not os.path.exists(pdf_p):
        return jsonify({"error": f"PDF file not found: {pdf_p}"}), 400
    try:
        details = parse_procurement_details(pdf_p)
        return jsonify(details)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/insert", methods=["POST"])
def api_insert():
    data = request.get_json() or {}
    html_p = clean_path(data.get("html_path", "")) or DEFAULT_HTML
    details = data.get("details", {})
    link = clean_url(data.get("link", ""))

    if not os.path.exists(html_p):
        return jsonify({"error": f"HTML file not found: {html_p}"}), 400

    try:
        row = build_table_row(details, link)
        ok = insert_row_into_html(html_p, row, details.get("date_posted", ""))
        if ok:
            format_html_file(html_p)
            return jsonify({"success": True})
        else:
            return jsonify({"error": "Failed to find matching Year/Month in HTML file."}), 400
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/format", methods=["POST"])
def api_format():
    data = request.get_json() or {}
    html_p = clean_path(data.get("html_path", "")) or DEFAULT_HTML
    if not os.path.exists(html_p):
        return jsonify({"error": f"HTML file not found: {html_p}"}), 400
    try:
        format_html_file(html_p)
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/batch", methods=["POST"])
def api_batch():
    data = request.get_json() or {}
    html_p = clean_path(data.get("html_path", "")) or DEFAULT_HTML
    lines_raw = data.get("lines", "")
    lines = [l.strip() for l in lines_raw.splitlines() if l.strip() and not l.strip().startswith("#")]

    if not os.path.exists(html_p):
        return jsonify({"error": f"HTML file not found: {html_p}"}), 400

    success_count = 0
    for line in lines:
        if "|" in line:
            parts = line.split("|", 1)
        elif "\t" in line:
            parts = line.split("\t", 1)
        else:
            parts = line.split(None, 1)

        pdf_p = clean_path(parts[0]) if len(parts) > 0 else ""
        link = clean_url(parts[1]) if len(parts) > 1 else ""

        if not os.path.exists(pdf_p):
            continue

        try:
            details = parse_procurement_details(pdf_p)
            row = build_table_row(details, link)
            if insert_row_into_html(html_p, row, details.get("date_posted", "")):
                success_count += 1
        except Exception:
            pass

    format_html_file(html_p)
    return jsonify({"success": True, "success_count": success_count})


def main():
    port = 5000
    print(f"Starting Procurement Web Assistant on http://localhost:{port}...")
    Timer(1.2, lambda: webbrowser.open(f"http://localhost:{port}")).start()
    app.run(host="127.0.0.1", port=port, debug=False)


if __name__ == "__main__":
    main()
