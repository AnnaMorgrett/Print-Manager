#!/usr/bin/env python3
"""
main.py - L121 PRO Print Manager (fixed type hints + verbose per-file debug)

Requirements (Windows):
  pip install PyMuPDF numpy pywin32

Run from a terminal to see full debug output.
"""

import os
import json
import fitz
import numpy as np
import tempfile
import shutil
import subprocess
import threading
import traceback
import pythoncom
import win32com.client
import win32print
import win32api

from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

CONFIG_FILE = "config.json"

print("========================================")
print("=== L121 PRO Print Manager (fixed) ===")
print("========================================")

# -----------------------
# Defaults & config
# -----------------------
DEFAULT_CONFIG = {
    "printer_name": "Epson L121",
    "printer_technology": "Piezoelectric Printhead",
    "printer_type": "Print",
    "printer_max_dpi_x": 720,
    "printer_max_dpi_y": 720,
    "printer_speed_ipm_black": 9.0,      # A4 simplex
    "printer_speed_ipm_color": 4.8,      # A4 simplex
    "paper_cost": 126,                   # Rp per sheet
    "ink_cost_min": 150,                 # Rp per page (low coverage)
    "ink_cost_max": 300,                 # Rp per page (high coverage)
    "overhead_min": 50,                  # listrik + maintenance (low)
    "overhead_max": 100,                 # listrik + maintenance (high)
    "price_min_per_page": 400,           # floor internal / sekolah
    "price_ideal_per_page": 600,         # floor usaha sehat
    "price_max_per_page": 800,           # floor batas umum wajar
    "safe_margin_min": 0.10,             # minimum wajib untung 10% dari modal
    "safe_margin_ideal": 0.60,           # ideal target ~60% di atas modal
    "safe_margin_max": 0.90,             # maksimum target ~90% di atas modal
    "analysis_dpi": 200,                 # lebih akurat dari 72 (lebih lambat)
    "analysis_downsample_factor": 1,     # 1 = tanpa downsample (paling akurat)
    "analysis_white_threshold": 245,     # >= threshold dianggap putih
    "analysis_use_physical_cores": True, # True = pakai semua core fisik
    "analysis_workers": 0,               # 0 = auto (physical cores)
}

def safe_print_exc(prefix="[EXC]"):
    print(prefix)
    traceback.print_exc()

def load_config():
    print("[DEBUG] Loading config...")
    cfg = {}
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r") as f:
                cfg = json.load(f)
            print("[DEBUG] Config loaded from", CONFIG_FILE)
        except Exception:
            print("[ERROR] Failed reading config; using defaults")
            safe_print_exc()
            cfg = {}
    merged = DEFAULT_CONFIG.copy()
    merged.update(cfg or {})
    try:
        with open(CONFIG_FILE, "w") as f:
            json.dump(merged, f, indent=2)
    except Exception:
        print("[WARN] Could not write config file")
    return merged

config = load_config()

# -----------------------
# helpers
# -----------------------
def is_pdf_file(p: Path):
    return p.suffix.lower() == ".pdf"

def is_docx_file(p: Path):
    return p.suffix.lower() == ".docx"

def is_doc_file(p: Path):
    return p.suffix.lower() == ".doc"

def is_supported_input_file(p: Path):
    s = p.suffix.lower()
    return s in (".pdf", ".docx", ".doc")

def get_physical_core_count() -> int:
    """
    Best-effort physical core detection on Windows.
    Fallback ke logical cores jika query gagal.
    """
    try:
        cmd = (
            "Get-CimInstance Win32_Processor | "
            "Measure-Object -Property NumberOfCores -Sum | "
            "Select-Object -ExpandProperty Sum"
        )
        out = subprocess.check_output(
            ["powershell", "-NoProfile", "-Command", cmd],
            text=True,
            timeout=5,
        ).strip()
        cores = int(out)
        if cores > 0:
            return cores
    except Exception:
        pass

    logical = os.cpu_count() or 1
    return max(1, logical)

def get_analysis_settings() -> tuple[int, int, int, int]:
    dpi = int(config.get("analysis_dpi", DEFAULT_CONFIG["analysis_dpi"]))
    downsample = int(config.get("analysis_downsample_factor", DEFAULT_CONFIG["analysis_downsample_factor"]))
    white_threshold = int(config.get("analysis_white_threshold", DEFAULT_CONFIG["analysis_white_threshold"]))

    use_physical = bool(config.get("analysis_use_physical_cores", DEFAULT_CONFIG["analysis_use_physical_cores"]))
    requested_workers = int(config.get("analysis_workers", DEFAULT_CONFIG["analysis_workers"]))

    if requested_workers > 0:
        workers = requested_workers
    elif use_physical:
        workers = get_physical_core_count()
    else:
        workers = max(1, os.cpu_count() or 1)

    max_dpi_x = int(config.get("printer_max_dpi_x", DEFAULT_CONFIG["printer_max_dpi_x"]))
    max_dpi_y = int(config.get("printer_max_dpi_y", DEFAULT_CONFIG["printer_max_dpi_y"]))
    printer_dpi_limit = max(72, min(max_dpi_x, max_dpi_y))

    dpi = max(72, min(dpi, printer_dpi_limit))
    downsample = max(1, downsample)
    white_threshold = max(200, min(254, white_threshold))
    workers = max(1, workers)
    return dpi, downsample, white_threshold, workers

def estimate_color_print_time(total_pages: int) -> tuple[int, int]:
    speed_ipm_color = float(config.get("printer_speed_ipm_color", DEFAULT_CONFIG["printer_speed_ipm_color"]))
    if speed_ipm_color <= 0:
        return 0, 0
    total_minutes = total_pages / speed_ipm_color
    mins = int(total_minutes)
    secs = int(round((total_minutes - mins) * 60))
    if secs == 60:
        mins += 1
        secs = 0
    return mins, secs

# -----------------------
# DOC/DOCX -> PDF conversion (safe)
# -----------------------
def convert_to_pdf(input_path: str, output_path: str):
    """
    Convert .doc/.docx to PDF using Word COM.
    """
    print(f"[DEBUG] convert_to_pdf: FROM: {input_path}")
    print(f"                       TO:   {output_path}")
    pythoncom.CoInitialize()
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(str(input_path), ReadOnly=True, AddToRecentFiles=False)
        doc.SaveAs(str(output_path), FileFormat=17)  # wdFormatPDF
        doc.Close(False)
        word.Quit()
        print("[DEBUG] convert_to_pdf -> success")
    except Exception:
        print("[ERROR] convert_to_pdf failed for:", input_path)
        safe_print_exc()
        raise
    finally:
        pythoncom.CoUninitialize()

# -----------------------
# PDF analysis (coverage)
# return tuple[int, float] -> (pages, avg_coverage)
# -----------------------
def analyze_pdf(path: str, dpi: int, downsample_factor: int, white_threshold: int) -> tuple[int, float]:
    try:
        path = str(Path(path).resolve())
        print(f"[DEBUG] Analyzing PDF: {path}")
        doc = fitz.open(path)
        pages = len(doc)
        if pages == 0:
            doc.close()
            return 0, 0.0

        total_coverage = 0.0
        for i in range(pages):
            page = doc.load_page(i)
            pix = page.get_pixmap(dpi=dpi)
            arr = np.frombuffer(pix.samples, dtype=np.uint8)
            try:
                arr = arr.reshape((pix.height, pix.width, pix.n))
            except Exception:
                # fallback to grayscale
                try:
                    arr = arr.reshape((pix.height, pix.width))
                    arr = np.stack([arr, arr, arr], axis=2)
                except Exception:
                    print("[WARN] Unexpected pix shape; counting page as 0 coverage")
                    continue

            if downsample_factor > 1:
                arr = arr[::downsample_factor, ::downsample_factor, :]

            # pixel dianggap putih jika semua channel >= threshold
            white_mask = np.all(arr >= white_threshold, axis=2)
            white_fraction = float(np.mean(white_mask))
            coverage = 1.0 - white_fraction
            total_coverage += coverage

        avg_coverage = total_coverage / pages if pages else 0.0
        doc.close()
        print(f"[DEBUG] Pages: {pages}, AvgCoverage: {avg_coverage:.4f}")
        return pages, float(avg_coverage)
    except Exception:
        print("[ERROR] analyze_pdf failed for:", path)
        safe_print_exc()
        return 0, 0.0

def process_input_file(
    input_path: Path,
    tempdir: str,
    dpi: int,
    downsample_factor: int,
    white_threshold: int,
) -> tuple[str | None, int, float]:
    """
    Process satu file end-to-end (1 task = 1 file):
    - PDF: langsung analyze
    - DOC/DOCX: convert ke PDF dulu, lalu analyze
    """
    try:
        src = input_path.resolve()
        if is_pdf_file(input_path):
            pages, coverage = analyze_pdf(str(src), dpi, downsample_factor, white_threshold)
            return str(src), pages, coverage

        if is_docx_file(input_path) or is_doc_file(input_path):
            safe_stem = input_path.stem.replace(" ", "_")
            ext = input_path.suffix.lower().replace(".", "")
            out_pdf = Path(tempdir) / f"{safe_stem}__{ext}.pdf"
            convert_to_pdf(str(src), str(out_pdf))
            pages, coverage = analyze_pdf(str(out_pdf.resolve()), dpi, downsample_factor, white_threshold)
            return str(out_pdf.resolve()), pages, coverage

        return None, 0, 0.0
    except Exception:
        print(f"[ERROR] process_input_file failed for: {input_path}")
        safe_print_exc()
        return None, 0, 0.0

def estimate_page_modal(coverage: float) -> float:
    """
    Estimasi modal per halaman berbasis coverage:
    - Ink dipetakan linear dari 5%..12% ke rentang Rp150..Rp300
    - Overhead dipetakan linear dari 5%..12% ke rentang Rp50..Rp100
    """
    cov_pct = max(0.0, coverage * 100.0)
    t = (cov_pct - 5.0) / 7.0
    t = max(0.0, min(1.0, t))

    paper_cost = float(config.get("paper_cost", DEFAULT_CONFIG["paper_cost"]))
    ink_min = float(config.get("ink_cost_min", DEFAULT_CONFIG["ink_cost_min"]))
    ink_max = float(config.get("ink_cost_max", DEFAULT_CONFIG["ink_cost_max"]))
    overhead_min = float(config.get("overhead_min", DEFAULT_CONFIG["overhead_min"]))
    overhead_max = float(config.get("overhead_max", DEFAULT_CONFIG["overhead_max"]))

    ink_cost = ink_min + (ink_max - ink_min) * t
    overhead = overhead_min + (overhead_max - overhead_min) * t
    return paper_cost + ink_cost + overhead

def compute_file_prices(pages: int, coverage: float) -> tuple[float, int, int, int]:
    modal_per_page = estimate_page_modal(coverage)
    modal_total = modal_per_page * pages

    min_rate = float(config.get("price_min_per_page", DEFAULT_CONFIG["price_min_per_page"]))
    ideal_rate = float(config.get("price_ideal_per_page", DEFAULT_CONFIG["price_ideal_per_page"]))
    max_rate = float(config.get("price_max_per_page", DEFAULT_CONFIG["price_max_per_page"]))

    safe_min = float(config.get("safe_margin_min", DEFAULT_CONFIG["safe_margin_min"]))
    safe_ideal = float(config.get("safe_margin_ideal", DEFAULT_CONFIG["safe_margin_ideal"]))
    safe_max = float(config.get("safe_margin_max", DEFAULT_CONFIG["safe_margin_max"]))

    # Floor per halaman tetap dipakai, tapi wajib tunduk ke threshold aman berbasis modal.
    min_total = max(pages * min_rate, modal_total * (1.0 + safe_min))
    ideal_total = max(pages * ideal_rate, modal_total * (1.0 + safe_ideal), min_total)
    max_total = max(pages * max_rate, modal_total * (1.0 + safe_max), ideal_total)
    return modal_total, int(round(min_total)), int(round(ideal_total)), int(round(max_total))

def compute_pricing(pr_results):
    total_pages = 0
    total_modal = 0.0
    total_min = 0
    total_ideal = 0
    total_max = 0

    print("[DEBUG] --- Per-file cost breakdown ---")
    for idx, (pages, coverage) in enumerate(pr_results, start=1):
        subtotal_modal, file_min, file_ideal, file_max = compute_file_prices(pages, coverage)
        print(
            f"[DEBUG] file#{idx}: pages={pages}, coverage={coverage*100:.2f}%, "
            f"modal/subtotal={subtotal_modal:.2f}, min={file_min}, ideal={file_ideal}, max={file_max}"
        )
        total_pages += pages
        total_modal += subtotal_modal
        total_min += file_min
        total_ideal += file_ideal
        total_max += file_max

    totals = {
        "total_pages": total_pages,
        "total_modal": int(round(total_modal)),
        "total_min": int(total_min),
        "total_ideal": int(total_ideal),
        "total_max": int(total_max),
    }
    print(f"[DEBUG] Totals: {totals}")
    return totals

# -----------------------
# GUI App
# -----------------------
class App:
    def __init__(self, root):
        print("[DEBUG] Initializing GUI")
        self.root = root
        self.root.title("L121 PRO Print Manager (Fixed)")
        self.root.geometry("960x640")

        self.folder = None
        self.tempdir = tempfile.mkdtemp(prefix="l121_pm_")
        self.pdf_list = []
        self.analysis_results = []
        self.scanned = False

        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        print(f"[DEBUG] Temp dir: {self.tempdir}")
        try:
            print(f"[DEBUG] Default printer: {win32print.GetDefaultPrinter()}")
        except Exception:
            print("[WARN] Cannot get default printer")

    def _build_ui(self):
        frm = ttk.Frame(self.root, padding=12)
        frm.pack(fill="both", expand=True)

        header = ttk.Label(frm, text="L121 Professional Print Manager", font=("Segoe UI", 18, "bold"))
        header.pack(anchor="w", pady=(0,8))

        ctl = ttk.Frame(frm)
        ctl.pack(fill="x", pady=6)

        self.btn_select = ttk.Button(ctl, text="Select Folder", command=self._on_select_folder)
        self.btn_select.pack(side="left", padx=6)

        self.btn_scan = ttk.Button(ctl, text="SCAN (convert+analyze)", command=self._on_scan, state="disabled")
        self.btn_scan.pack(side="left", padx=6)

        self.btn_print = ttk.Button(ctl, text="PRINT ALL", command=self._on_print, state="disabled")
        self.btn_print.pack(side="left", padx=6)

        self.btn_props = ttk.Button(ctl, text="Printer Properties", command=self._open_printer_props)
        self.btn_props.pack(side="left", padx=6)

        lf = ttk.LabelFrame(frm, text="Files (PDF list after conversion)")
        lf.pack(fill="both", expand=True, pady=10)

        cols = ("file", "pages", "coverage", "min_price", "ideal_price", "max_price")
        self.tree = ttk.Treeview(lf, columns=cols, show="headings")
        self.tree.heading("file", text="File")
        self.tree.heading("pages", text="Pages")
        self.tree.heading("coverage", text="Coverage")
        self.tree.heading("min_price", text="Minimum Aman")
        self.tree.heading("ideal_price", text="Ideal")
        self.tree.heading("max_price", text="Maximum")
        self.tree.column("file", width=640)
        self.tree.column("pages", width=80, anchor="center")
        self.tree.column("coverage", width=120, anchor="center")
        self.tree.column("min_price", width=120, anchor="e")
        self.tree.column("ideal_price", width=120, anchor="e")
        self.tree.column("max_price", width=120, anchor="e")
        self.tree.pack(fill="both", expand=True, side="left")

        scr = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview)
        scr.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scr.set)

        wrap = ttk.Frame(frm)
        wrap.pack(fill="x", pady=6)

        self.progress = ttk.Progressbar(wrap, orient="horizontal", length=500, mode="determinate")
        self.progress.pack(side="left", padx=6)

        self.summary_label = ttk.Label(
            wrap,
            text=(
                "Total Pages: 0    Modal Estimasi: Rp 0    "
                "Minimum Aman: Rp 0    Ideal: Rp 0    Maximum: Rp 0    ETA Warna: 0m 0dtk"
            ),
        )
        self.summary_label.pack(side="left", padx=12)

    def _on_select_folder(self):
        folder = filedialog.askdirectory()
        if not folder:
            print("[DEBUG] Folder selection cancelled")
            return
        self.folder = Path(folder)
        print(f"[DEBUG] Folder selected: {self.folder}")
        self.btn_scan.config(state="normal")
        self.scanned = False
        self.pdf_list.clear()
        self.analysis_results.clear()
        self.tree.delete(*self.tree.get_children())
        self.progress["value"] = 0
        self.summary_label.config(
            text=(
                "Total Pages: 0    Modal Estimasi: Rp 0    "
                "Minimum Aman: Rp 0    Ideal: Rp 0    Maximum: Rp 0    ETA Warna: 0m 0dtk"
            )
        )
        self.btn_print.config(state="disabled")

    def _on_scan(self):
        if not self.folder:
            messagebox.showwarning("No folder", "Select a folder first.")
            return
        t = threading.Thread(target=self._scan_worker, daemon=True)
        t.start()

    def _scan_worker(self):
        try:
            print("[DEBUG] Scan worker started")
            files = [f for f in self.folder.iterdir() if is_supported_input_file(f)]
            if not files:
                print("[WARN] No PDF or convertible docs found")
                self.root.after(
                    0,
                    lambda: messagebox.showwarning(
                        "No files", "No PDF / DOCX / DOC files found in folder."
                    ),
                )
                return

            n = len(files)
            self.progress["maximum"] = n
            self.progress["value"] = 0
            self.pdf_list = []
            self.analysis_results = []

            dpi, downsample_factor, white_threshold, workers = get_analysis_settings()
            workers = min(workers, n)
            print(
                f"[DEBUG] Analysis settings: dpi={dpi}, downsample={downsample_factor}, "
                f"white_threshold={white_threshold}, workers={workers}"
            )

            with ThreadPoolExecutor(max_workers=workers) as ex:
                futures = {
                    ex.submit(
                        process_input_file,
                        f,
                        self.tempdir,
                        dpi,
                        downsample_factor,
                        white_threshold,
                    ): f
                    for f in files
                }
                completed = 0
                for fut in as_completed(futures):
                    src = futures[fut]
                    try:
                        pdf_path, pages, coverage = fut.result()
                    except Exception:
                        pdf_path = None
                        pages, coverage = 0, 0.0
                        safe_print_exc(prefix="[ERROR] analyze_pdf future except")
                    if pdf_path:
                        self.pdf_list.append(pdf_path)
                        self.analysis_results.append((pages, coverage))
                        self.root.after(0, self._insert_tree_row, pdf_path, pages, coverage)
                    else:
                        print(f"[WARN] Skipped file due to processing failure: {src}")
                    completed += 1
                    self.root.after(0, self.progress.step, 1)
                    print(f"[DEBUG] Progress: {completed}/{n}")

            if not self.analysis_results:
                self.root.after(
                    0,
                    lambda: messagebox.showwarning(
                        "Scan result",
                        "Semua file gagal diproses. Cek terminal untuk detail error.",
                    ),
                )
                return

            totals = compute_pricing(self.analysis_results)
            self.root.after(0, self._update_summary, totals)
            self.scanned = True
            self.root.after(0, lambda: self.btn_print.config(state="normal"))
            print("[DEBUG] Scan worker finished successfully")
        except Exception:
            print("[FATAL] Scan worker crashed")
            safe_print_exc()
            self.root.after(
                0,
                lambda: messagebox.showerror(
                    "Scan error", "An error occurred during scanning. See terminal."
                ),
            )

    def _format_rp(self, value: float) -> str:
        return f"Rp {int(round(value)):,}".replace(",", ".")

    def _insert_tree_row(self, pdf_path, pages, coverage):
        display_name = Path(pdf_path).name
        _, file_min, file_ideal, file_max = compute_file_prices(pages, coverage)

        self.tree.insert(
            "",
            "end",
            values=(
                display_name,
                pages,
                f"{coverage*100:.1f}%",
                self._format_rp(file_min),
                self._format_rp(file_ideal),
                self._format_rp(file_max),
            ),
        )

    def _update_summary(self, totals):
        eta_mins, eta_secs = estimate_color_print_time(totals["total_pages"])
        self.summary_label.config(
            text=(
                f"Total Pages: {totals['total_pages']}    "
                f"Modal Estimasi: {self._format_rp(totals['total_modal'])}    "
                f"Minimum Aman: {self._format_rp(totals['total_min'])}    "
                f"Ideal: {self._format_rp(totals['total_ideal'])}    "
                f"Maximum: {self._format_rp(totals['total_max'])}    "
                f"ETA Warna: {eta_mins}m {eta_secs}dtk"
            )
        )

    def _on_print(self):
        if not self.scanned:
            messagebox.showwarning("Not scanned", "Scan first before printing.")
            return
        try:
            for p in self.pdf_list:
                print(f"[DEBUG] Sending to printer: {p}")
                try:
                    win32api.ShellExecute(0, "print", p, None, ".", 0)
                except Exception:
                    safe_print_exc(prefix=f"[ERROR] ShellExecute failed for {p}")
            messagebox.showinfo("Print", "Print commands sent. Check printer queue.")
        except Exception:
            safe_print_exc(prefix="[ERROR] Print routine failed")
            messagebox.showerror("Print error", "Printing failed. See terminal for details.")

    def _open_printer_props(self):
        try:
            printer = win32print.GetDefaultPrinter()
            print(f"[DEBUG] Opening properties for: {printer}")
            subprocess.run(f'rundll32 printui.dll,PrintUIEntry /e /n "{printer}"', shell=True)
        except Exception:
            safe_print_exc(prefix="[ERROR] Open printer properties failed")
            messagebox.showerror("Printer", "Failed to open printer properties. See terminal.")

    def _on_close(self):
        print("[DEBUG] Closing app, cleaning temp dir...")
        try:
            shutil.rmtree(self.tempdir, ignore_errors=True)
            print("[DEBUG] Temp dir removed:", self.tempdir)
        except Exception:
            safe_print_exc(prefix="[WARN] Temp cleanup failed")
        self.root.destroy()

# -----------------------
# Main
# -----------------------
def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
