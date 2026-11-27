"""
Procurement Automation - Desktop GUI
A simple, modern Windows desktop interface to paste PDF paths and Google Drive links,
extract fields via OCR, review/edit, and insert into the HTML table.
"""

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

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


class ProcurementApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("Procurement Table Assistant")
        self.geometry("820x720")
        self.minsize(750, 600)

        # Apply modern ttk theme
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except Exception:
            pass

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self):
        self.style.configure("TLabel", font=("Segoe UI", 9))
        self.style.configure("TButton", font=("Segoe UI", 9, "bold"), padding=5)
        self.style.configure("Header.TLabel", font=("Segoe UI", 12, "bold"), foreground="#1a365d")
        self.style.configure("SubHeader.TLabel", font=("Segoe UI", 10, "bold"), foreground="#2b6cb0")
        self.style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"), foreground="#ffffff", background="#2b6cb0", padding=6)
        self.style.map("Accent.TButton", background=[("active", "#2c5282")])
        self.style.configure("Success.TButton", font=("Segoe UI", 10, "bold"), foreground="#ffffff", background="#2f855a", padding=6)
        self.style.map("Success.TButton", background=[("active", "#22543d")])

    def _build_ui(self):
        # Notebook for Tabs
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Tab 1: Single Item
        self.tab_single = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_single, text="  Single Entry  ")
        self._build_single_tab()

        # Tab 2: Batch Paste
        self.tab_batch = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_batch, text="  Batch Paste Mode  ")
        self._build_batch_tab()

        # Bottom Status Bar
        self.status_frame = ttk.Frame(self, relief=tk.SUNKEN, padding=(6, 4))
        self.status_frame.pack(fill=tk.X, side=tk.BOTTOM)
        self.status_var = tk.StringVar(value="Ready")
        self.status_label = ttk.Label(self.status_frame, textvariable=self.status_var, font=("Segoe UI", 9))
        self.status_label.pack(side=tk.LEFT)

    def _build_single_tab(self):
        parent = self.tab_single

        # 1. Inputs Section
        lbl_header = ttk.Label(parent, text="1. Enter PDF Path and Download Link", style="Header.TLabel")
        lbl_header.pack(anchor="w", pady=(0, 6))

        input_frame = ttk.LabelFrame(parent, text=" Source Inputs ", padding=10)
        input_frame.pack(fill=tk.X, pady=(0, 10))

        # Target HTML
        row0 = ttk.Frame(input_frame)
        row0.pack(fill=tk.X, pady=2)
        ttk.Label(row0, text="HTML File:", width=14, anchor="w").pack(side=tk.LEFT)
        self.html_var = tk.StringVar(value=os.path.join(SCRIPT_DIR, "11122026.thml"))
        self.html_entry = ttk.Entry(row0, textvariable=self.html_var)
        self.html_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        ttk.Button(row0, text="Browse...", width=9, command=self._browse_html).pack(side=tk.LEFT)

        # PDF Path
        row1 = ttk.Frame(input_frame)
        row1.pack(fill=tk.X, pady=4)
        ttk.Label(row1, text="PDF File Path:", width=14, anchor="w").pack(side=tk.LEFT)
        self.pdf_var = tk.StringVar()
        self.pdf_entry = ttk.Entry(row1, textvariable=self.pdf_var)
        self.pdf_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        ttk.Button(row1, text="Browse...", width=9, command=self._browse_pdf).pack(side=tk.LEFT)

        # Download Link
        row2 = ttk.Frame(input_frame)
        row2.pack(fill=tk.X, pady=4)
        ttk.Label(row2, text="Google Drive Link:", width=14, anchor="w").pack(side=tk.LEFT)
        self.link_var = tk.StringVar()
        self.link_entry = ttk.Entry(row2, textvariable=self.link_var)
        self.link_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        # Action Buttons for Step 1
        btn_frame1 = ttk.Frame(input_frame)
        btn_frame1.pack(fill=tk.X, pady=(6, 0))
        self.btn_extract = ttk.Button(btn_frame1, text="🔍 Extract Fields via OCR", style="Accent.TButton", command=self._start_extract)
        self.btn_extract.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(btn_frame1, text="Format HTML Table", command=self._format_html_direct).pack(side=tk.RIGHT)

        # 2. Extracted Fields Review & Edit
        lbl_review = ttk.Label(parent, text="2. Review & Edit Extracted Information", style="Header.TLabel")
        lbl_review.pack(anchor="w", pady=(8, 6))

        form_frame = ttk.LabelFrame(parent, text=" Table Fields ", padding=10)
        form_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Grid of editable fields
        self.fields = {
            "quotation_no": ("Quotation No:", tk.StringVar()),
            "bac_res_no": ("BAC RES. No:", tk.StringVar()),
            "pr_no": ("PR No:", tk.StringVar()),
            "purpose": ("Purpose:", tk.StringVar()),
            "abc": ("ABC (Budget):", tk.StringVar()),
            "mode": ("Mode of Proc:", tk.StringVar(value="NP-SVP")),
            "delivery_period": ("Delivery Period:", tk.StringVar(value="60 Calendar Days")),
            "date_posted": ("Date Posted:", tk.StringVar()),
            "deadline": ("Deadline:", tk.StringVar()),
        }

        # Row layout
        r = 0
        for key in ["quotation_no", "bac_res_no", "pr_no"]:
            label, var = self.fields[key]
            ttk.Label(form_frame, text=label).grid(row=r, column=0, sticky="w", pady=3, padx=(0, 4))
            ttk.Entry(form_frame, textvariable=var, width=28).grid(row=r, column=1, sticky="ew", pady=3, padx=(0, 12))
            r += 1

        r = 0
        for key in ["abc", "mode", "delivery_period"]:
            label, var = self.fields[key]
            ttk.Label(form_frame, text=label).grid(row=r, column=2, sticky="w", pady=3, padx=(0, 4))
            ttk.Entry(form_frame, textvariable=var, width=28).grid(row=r, column=3, sticky="ew", pady=3)
            r += 1

        # Dates row
        ttk.Label(form_frame, text="Date Posted:").grid(row=3, column=0, sticky="w", pady=3)
        ttk.Entry(form_frame, textvariable=self.fields["date_posted"][1]).grid(row=3, column=1, sticky="ew", pady=3, padx=(0, 12))

        ttk.Label(form_frame, text="Deadline:").grid(row=3, column=2, sticky="w", pady=3)
        ttk.Entry(form_frame, textvariable=self.fields["deadline"][1]).grid(row=3, column=3, sticky="ew", pady=3)

        # Purpose spans all columns
        ttk.Label(form_frame, text="Purpose:").grid(row=4, column=0, sticky="nw", pady=(6, 3))
        self.txt_purpose = tk.Text(form_frame, height=3, font=("Segoe UI", 9), wrap=tk.WORD)
        self.txt_purpose.grid(row=4, column=1, columnspan=3, sticky="ew", pady=(6, 3))

        form_frame.columnconfigure(1, weight=1)
        form_frame.columnconfigure(3, weight=1)

        # Step 3: Insert Button
        self.btn_insert = ttk.Button(parent, text="✔ Add to HTML Table & Format", style="Success.TButton", command=self._insert_entry)
        self.btn_insert.pack(fill=tk.X, pady=(0, 4))

    def _build_batch_tab(self):
        parent = self.tab_batch

        ttk.Label(parent, text="Batch Paste: Multiple Files & Links", style="Header.TLabel").pack(anchor="w", pady=(0, 4))
        help_text = (
            "Paste your paths and Google Drive links below (one per line).\n"
            "Format: <PDF Path> | <Google Drive Link>  OR  tab-separated"
        )
        ttk.Label(parent, text=help_text, foreground="#4a5568").pack(anchor="w", pady=(0, 6))

        self.batch_text = tk.Text(parent, height=12, font=("Consolas", 9), wrap=tk.NONE)
        self.batch_text.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Example insert
        self.batch_text.insert(
            "1.0",
            "# Example:\n"
            "# C:\\path\\to\\file1.pdf | https://drive.google.com/file/d/.../view?usp=sharing\n"
            "# C:\\path\\to\\file2.pdf | https://drive.google.com/file/d/.../view?usp=sharing\n"
        )

        btn_batch = ttk.Button(parent, text="⚡ Process All Lines & Insert into HTML", style="Success.TButton", command=self._start_batch)
        btn_batch.pack(fill=tk.X, pady=(0, 4))

    def _browse_pdf(self):
        f = filedialog.askopenfilename(
            title="Select Procurement RFQ PDF",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
            initialdir=os.path.join(SCRIPT_DIR, "11182026") if os.path.exists(os.path.join(SCRIPT_DIR, "11182026")) else SCRIPT_DIR,
        )
        if f:
            self.pdf_var.set(f)

    def _browse_html(self):
        f = filedialog.askopenfilename(
            title="Select HTML Table File",
            filetypes=[("THML/HTML files", "*.thml;*.html"), ("All files", "*.*")],
            initialdir=SCRIPT_DIR,
        )
        if f:
            self.html_var.set(f)

    def _set_status(self, text):
        self.status_var.set(text)
        self.update_idletasks()

    def _start_extract(self):
        pdf_p = clean_path(self.pdf_var.get())
        if not pdf_p or not os.path.exists(pdf_p):
            messagebox.showerror("Error", f"PDF file does not exist:\n{pdf_p}")
            return

        self._set_status(f"Running OCR on '{os.path.basename(pdf_p)}'...")
        self.btn_extract.config(state=tk.DISABLED)

        def worker():
            try:
                data = parse_procurement_details(pdf_p)
                self.after(0, lambda: self._apply_extracted_data(data))
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("OCR Error", str(e)))
                self.after(0, lambda: self._set_status("OCR failed."))
            finally:
                self.after(0, lambda: self.btn_extract.config(state=tk.NORMAL))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_extracted_data(self, data):
        for k in ["quotation_no", "bac_res_no", "pr_no", "abc", "mode", "delivery_period", "date_posted", "deadline"]:
            if k in self.fields:
                self.fields[k][1].set(data.get(k, ""))

        self.txt_purpose.delete("1.0", tk.END)
        self.txt_purpose.insert("1.0", data.get("purpose", ""))

        self._set_status(f"Extracted fields for {data.get('quotation_no', 'RFQ')}. Please review and click 'Add to HTML'.")

    def _insert_entry(self):
        html_p = clean_path(self.html_var.get())
        if not os.path.exists(html_p):
            messagebox.showerror("Error", f"HTML file does not exist:\n{html_p}")
            return

        link = clean_url(self.link_var.get())
        if not link:
            if not messagebox.askyesno("Warning", "No Google Drive download link was provided.\nDo you want to continue with an empty link?"):
                return

        quot = self.fields["quotation_no"][1].get().strip()
        if not quot:
            messagebox.showerror("Error", "Quotation No. is required.")
            return

        pdf_p = clean_path(self.pdf_var.get())
        pdf_fn = os.path.basename(pdf_p) if pdf_p else f"{quot}.pdf"

        details = {
            "quotation_no": quot,
            "bac_res_no": self.fields["bac_res_no"][1].get().strip(),
            "pr_no": self.fields["pr_no"][1].get().strip(),
            "purpose": self.txt_purpose.get("1.0", tk.END).strip(),
            "abc": self.fields["abc"][1].get().strip(),
            "mode": self.fields["mode"][1].get().strip() or "NP-SVP",
            "fund_source": "",
            "delivery_period": self.fields["delivery_period"][1].get().strip() or "60 Calendar Days",
            "date_posted": self.fields["date_posted"][1].get().strip(),
            "deadline": self.fields["deadline"][1].get().strip(),
            "pdf_filename": pdf_fn,
        }

        row = build_table_row(details, link)
        self._set_status("Inserting row into HTML...")

        ok = insert_row_into_html(html_p, row, details["date_posted"])
        if ok:
            format_html_file(html_p)
            self._set_status(f"Success! {quot} added to {os.path.basename(html_p)}")
            messagebox.showinfo("Success", f"Successfully added {quot} to {os.path.basename(html_p)} and formatted!")
        else:
            self._set_status("Failed to insert row.")
            messagebox.showerror("Error", "Could not locate the correct Year/Month table section in the HTML file.")

    def _format_html_direct(self):
        html_p = clean_path(self.html_var.get())
        if not os.path.exists(html_p):
            messagebox.showerror("Error", f"HTML file does not exist:\n{html_p}")
            return
        self._set_status("Formatting HTML file with Prettier...")
        ok = format_html_file(html_p)
        if ok:
            self._set_status("HTML file formatted successfully.")
            messagebox.showinfo("Formatted", "HTML table formatted successfully with Prettier!")
        else:
            self._set_status("Formatting completed.")

    def _start_batch(self):
        raw_text = self.batch_text.get("1.0", tk.END).strip()
        lines = [line.strip() for line in raw_text.splitlines() if line.strip() and not line.strip().startswith("#")]
        if not lines:
            messagebox.showwarning("Empty", "No lines to process. Please paste at least one 'path | link' line.")
            return

        html_p = clean_path(self.html_var.get())
        if not os.path.exists(html_p):
            messagebox.showerror("Error", f"HTML file does not exist:\n{html_p}")
            return

        def batch_worker():
            total = len(lines)
            success_count = 0
            for i, line in enumerate(lines, 1):
                # split by | or \t
                if "|" in line:
                    parts = line.split("|", 1)
                elif "\t" in line:
                    parts = line.split("\t", 1)
                else:
                    parts = line.split(None, 1)

                pdf_p = clean_path(parts[0]) if len(parts) > 0 else ""
                link = clean_url(parts[1]) if len(parts) > 1 else ""

                if not os.path.exists(pdf_p):
                    self.after(0, lambda p=pdf_p: self._set_status(f"Skipping missing file: {p}"))
                    continue

                self.after(0, lambda idx=i, tot=total, fn=os.path.basename(pdf_p): self._set_status(f"Processing ({idx}/{tot}): {fn}..."))
                try:
                    details = parse_procurement_details(pdf_p)
                    row = build_table_row(details, link)
                    if insert_row_into_html(html_p, row, details["date_posted"]):
                        success_count += 1
                except Exception as e:
                    print(f"Error on {pdf_p}: {e}")

            # format at the end
            format_html_file(html_p)
            self.after(0, lambda: self._set_status(f"Batch completed: {success_count}/{total} entries added."))
            self.after(0, lambda: messagebox.showinfo("Batch Complete", f"Batch complete!\n{success_count} of {total} entries successfully added and formatted."))

        threading.Thread(target=batch_worker, daemon=True).start()


def main():
    app = ProcurementApp()
    app.mainloop()


if __name__ == "__main__":
    main()
