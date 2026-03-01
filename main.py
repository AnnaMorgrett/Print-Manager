#!/usr/bin/env python3
"""
main.py - L121 PRO Print Manager (fixed type hints + verbose per-file debug)

Requirements (Windows):
  pip install PyMuPDF numpy pywin32

Run from a terminal to see full debug output.
"""

import os
import json
import math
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
    "overhead_min": 50,                  # biaya operasional variabel (low)
    "overhead_max": 100,                 # biaya operasional variabel (high)
    "coverage_reference_pct": 5.0,       # basis ISO coverage untuk hitung tinta
    "use_ink_yield_model": True,         # pakai model yield tinta resmi printer
    "ink_yield_black_pages_5pct": 4500,  # Epson L121 claim @ ISO pattern
    "ink_yield_color_pages_5pct": 7500,  # Epson L121 claim @ ISO pattern
    "ink_price_black": 60500,            # Rp per bottle (default awal)
    "ink_price_cyan": 60500,             # Rp per bottle
    "ink_price_magenta": 60500,          # Rp per bottle
    "ink_price_yellow": 60500,           # Rp per bottle
    "ink_mix_color_share": 0.45,         # 0..1; asumsi porsi dokumen berwarna
    "ink_safety_factor": 1.20,           # antisipasi cleaning/purge/waste tinta
    "legacy_ink_floor_ratio": 0.40,      # minimal porsi dari model lama (0..1)
    "electricity_tariff_per_kwh": 1444.70, # PLN R-1 non-subsidi 1300-2200 VA
    "printer_power_watt_printing": 10.0, # Epson L121 printing mode
    "maintenance_reserve_per_page": 20,  # cadangan sparepart/servis ringan
    "printhead_reserve_per_page": 15,    # cadangan jangka panjang printhead
    "printer_purchase_price": 1700000,   # harga unit printer (estimasi)
    "printer_lifetime_pages": 50000,     # estimasi total halaman umur ekonomis
    "operator_monthly_cost": 0,          # isi jika ada gaji operator
    "rent_monthly_cost": 0,              # isi jika ada biaya tempat
    "internet_monthly_cost": 0,          # isi jika internet dibebankan ke usaha
    "other_monthly_cost": 0,             # biaya tetap lainnya
    "monthly_page_target": 1200,         # target volume/bulan
    "waste_rate": 0.03,                  # antisipasi salah print/reprint
    "price_min_per_page": 400,           # floor internal / sekolah
    "price_ideal_per_page": 600,         # floor usaha sehat
    "price_max_per_page": 800,           # floor batas umum wajar
    "use_page_floor_pricing": False,     # False = harga tidak terkunci kelipatan floor/page
    "setup_fee_min": 0,                  # biaya setup order (sekali per batch)
    "setup_fee_ideal": 0,                # biaya setup order ideal
    "setup_fee_max": 0,                  # biaya setup order maksimum
    "minimum_order_min": 0,              # minimum total order min
    "minimum_order_ideal": 20000,        # minimum total order ideal agar tidak terlalu murah
    "minimum_order_max": 25000,          # minimum total order maksimum
    "use_minimum_order_guard": False,    # False = ringkasan raw murni modal+margin
    "rounding_step": 500,                # step pembulatan rekomendasi harga
    "safe_margin_min": 0.10,             # minimum wajib untung 10% dari modal
    "safe_margin_ideal": 0.60,           # ideal target ~60% di atas modal
    "safe_margin_max": 0.90,             # maksimum target ~90% di atas modal
    "profit_min": 0.35,                  # rate laba minimum
    "profit_ideal": 1.25,                # rate laba ideal
    "profit_max": 1.50,                  # rate laba maksimum
    "analysis_dpi": 200,                 # lebih akurat dari 72 (lebih lambat)
    "analysis_downsample_factor": 1,     # 1 = tanpa downsample (paling akurat)
    "analysis_white_threshold": 245,     # legacy compatibility (ignored in full-color mode)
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
    # kept for config compatibility; full-color analyzer does not use hard white threshold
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

def empty_ink_profile() -> dict[str, float]:
    return {"coverage": 0.0, "c": 0.0, "m": 0.0, "y": 0.0, "k": 0.0}

# -----------------------
# PDF analysis (full-color continuous CMYK approximation)
# return tuple[int, dict] -> (pages, avg_ink_profile)
# -----------------------
def analyze_pdf(path: str, dpi: int, downsample_factor: int, white_threshold: int) -> tuple[int, dict[str, float]]:
    try:
        path = str(Path(path).resolve())
        print(f"[DEBUG] Analyzing PDF: {path}")
        doc = fitz.open(path)
        pages = len(doc)
        if pages == 0:
            doc.close()
            return 0, empty_ink_profile()

        total_coverage = 0.0
        total_c = 0.0
        total_m = 0.0
        total_y = 0.0
        total_k = 0.0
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

            if arr.ndim == 3 and arr.shape[2] >= 3:
                arr = arr[:, :, :3]
            elif arr.ndim == 2:
                arr = np.stack([arr, arr, arr], axis=2)
            else:
                print("[WARN] Unexpected color channel count; counting page as 0 coverage")
                continue

            if downsample_factor > 1:
                arr = arr[::downsample_factor, ::downsample_factor, :]

            # Full-color continuous analysis:
            # no hard thresholding; every pixel contributes proportionally.
            rgb = arr.astype(np.float32) / 255.0
            r = rgb[:, :, 0]
            g = rgb[:, :, 1]
            b = rgb[:, :, 2]

            k = 1.0 - np.maximum(np.maximum(r, g), b)
            den = 1.0 - k
            eps = 1e-6
            safe_den = np.where(den < eps, 1.0, den)
            c = (1.0 - r - k) / safe_den
            m = (1.0 - g - k) / safe_den
            y = (1.0 - b - k) / safe_den

            c = np.where(den < eps, 0.0, c)
            m = np.where(den < eps, 0.0, m)
            y = np.where(den < eps, 0.0, y)

            c = np.clip(c, 0.0, 1.0)
            m = np.clip(m, 0.0, 1.0)
            y = np.clip(y, 0.0, 1.0)
            k = np.clip(k, 0.0, 1.0)

            # Effective area coverage (0..1) from CMYK combination.
            # This behaves like "inked area" without binary white cutoff.
            coverage_map = 1.0 - ((1.0 - c) * (1.0 - m) * (1.0 - y) * (1.0 - k))
            total_coverage += float(np.mean(np.clip(coverage_map, 0.0, 1.0)))

            total_c += float(np.mean(c))
            total_m += float(np.mean(m))
            total_y += float(np.mean(y))
            total_k += float(np.mean(k))

        avg_coverage = total_coverage / pages if pages else 0.0
        profile = empty_ink_profile()
        if pages:
            profile = {
                "coverage": float(avg_coverage),
                "c": float(total_c / pages),
                "m": float(total_m / pages),
                "y": float(total_y / pages),
                "k": float(total_k / pages),
            }

        doc.close()
        print(
            f"[DEBUG] Pages: {pages}, AvgCoverage: {avg_coverage:.4f}, "
            f"CMYK=({profile['c']:.4f}, {profile['m']:.4f}, {profile['y']:.4f}, {profile['k']:.4f})"
        )
        return pages, profile
    except Exception:
        print("[ERROR] analyze_pdf failed for:", path)
        safe_print_exc()
        return 0, empty_ink_profile()

def process_input_file(
    input_path: Path,
    tempdir: str,
    dpi: int,
    downsample_factor: int,
    white_threshold: int,
) -> tuple[str | None, int, dict[str, float]]:
    """
    Process satu file end-to-end (1 task = 1 file):
    - PDF: langsung analyze
    - DOC/DOCX: convert ke PDF dulu, lalu analyze
    """
    try:
        src = input_path.resolve()
        if is_pdf_file(input_path):
            pages, ink_profile = analyze_pdf(str(src), dpi, downsample_factor, white_threshold)
            return str(src), pages, ink_profile

        if is_docx_file(input_path) or is_doc_file(input_path):
            safe_stem = input_path.stem.replace(" ", "_")
            ext = input_path.suffix.lower().replace(".", "")
            out_pdf = Path(tempdir) / f"{safe_stem}__{ext}.pdf"
            convert_to_pdf(str(src), str(out_pdf))
            pages, ink_profile = analyze_pdf(str(out_pdf.resolve()), dpi, downsample_factor, white_threshold)
            return str(out_pdf.resolve()), pages, ink_profile

        return None, 0, empty_ink_profile()
    except Exception:
        print(f"[ERROR] process_input_file failed for: {input_path}")
        safe_print_exc()
        return None, 0, empty_ink_profile()

def clamp(value: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, value))

def round_up_to_step(value: float, step: int) -> int:
    step = max(1, int(step))
    return int(math.ceil(max(0.0, float(value)) / step) * step)

def _get_cfg_float(key: str, default: float) -> float:
    try:
        return float(config.get(key, default))
    except Exception:
        return float(default)

def _estimate_ink_cost_from_yield(cov_pct: float, ink_profile: dict[str, float]) -> float | None:
    if not bool(config.get("use_ink_yield_model", DEFAULT_CONFIG["use_ink_yield_model"])):
        return None

    reference_pct = max(1.0, _get_cfg_float("coverage_reference_pct", DEFAULT_CONFIG["coverage_reference_pct"]))
    reference_cov = reference_pct / 100.0
    scale = max(0.0, cov_pct) / reference_pct

    yield_black = max(1.0, _get_cfg_float("ink_yield_black_pages_5pct", DEFAULT_CONFIG["ink_yield_black_pages_5pct"]))
    yield_color = max(1.0, _get_cfg_float("ink_yield_color_pages_5pct", DEFAULT_CONFIG["ink_yield_color_pages_5pct"]))

    fallback_price = _get_cfg_float("ink_price_per_color", 0.0) or _get_cfg_float("ink_price_black", DEFAULT_CONFIG["ink_price_black"])
    price_black = _get_cfg_float("ink_price_black", fallback_price)
    price_cyan = _get_cfg_float("ink_price_cyan", fallback_price)
    price_magenta = _get_cfg_float("ink_price_magenta", fallback_price)
    price_yellow = _get_cfg_float("ink_price_yellow", fallback_price)

    if reference_cov <= 0:
        return None

    c_usage = clamp(float(ink_profile.get("c", 0.0)), 0.0, 1.0)
    m_usage = clamp(float(ink_profile.get("m", 0.0)), 0.0, 1.0)
    y_usage = clamp(float(ink_profile.get("y", 0.0)), 0.0, 1.0)
    k_usage = clamp(float(ink_profile.get("k", 0.0)), 0.0, 1.0)

    c_cost = (price_cyan / yield_color) * (c_usage / reference_cov)
    m_cost = (price_magenta / yield_color) * (m_usage / reference_cov)
    y_cost = (price_yellow / yield_color) * (y_usage / reference_cov)
    k_cost = (price_black / yield_black) * (k_usage / reference_cov)
    cmyk_cost = c_cost + m_cost + y_cost + k_cost

    # Fallback safeguard if CMYK split becomes very low on grayscale docs.
    black_cost_5pct = price_black / yield_black
    color_cost_5pct = (price_cyan + price_magenta + price_yellow) / yield_color
    color_share = clamp(_get_cfg_float("ink_mix_color_share", DEFAULT_CONFIG["ink_mix_color_share"]), 0.0, 1.0)
    mixed_cost_fallback = ((1.0 - color_share) * black_cost_5pct) + (color_share * color_cost_5pct)

    safety_factor = max(1.0, _get_cfg_float("ink_safety_factor", DEFAULT_CONFIG["ink_safety_factor"]))
    return max(cmyk_cost, mixed_cost_fallback * scale) * safety_factor

def _estimate_fixed_operational_cost_per_page() -> float:
    operator_cost = _get_cfg_float("operator_monthly_cost", DEFAULT_CONFIG["operator_monthly_cost"])
    rent_cost = _get_cfg_float("rent_monthly_cost", DEFAULT_CONFIG["rent_monthly_cost"])
    internet_cost = _get_cfg_float("internet_monthly_cost", DEFAULT_CONFIG["internet_monthly_cost"])
    other_cost = _get_cfg_float("other_monthly_cost", DEFAULT_CONFIG["other_monthly_cost"])
    monthly_target = max(1.0, _get_cfg_float("monthly_page_target", DEFAULT_CONFIG["monthly_page_target"]))
    return (operator_cost + rent_cost + internet_cost + other_cost) / monthly_target

def estimate_page_modal(ink_profile: dict[str, float]) -> float:
    """
    Estimasi modal per halaman berbasis coverage + operasional:
    - Kertas
    - Tinta (blend model lama + model yield resmi)
    - Overhead variabel (cleaning cycle, handling, servis ringan)
    - Listrik per halaman
    - Depresiasi printer
    - Biaya tetap bulanan / target volume
    - Waste/reprint allowance
    """
    coverage = clamp(float(ink_profile.get("coverage", 0.0)), 0.0, 1.0)
    cov_pct = max(0.0, coverage * 100.0)
    t = (cov_pct - 5.0) / 7.0
    t = clamp(t, 0.0, 1.0)

    paper_cost = _get_cfg_float("paper_cost", DEFAULT_CONFIG["paper_cost"])
    paper_rim_price = _get_cfg_float("paper_rim_price", 0.0)
    paper_per_rim = max(1.0, _get_cfg_float("paper_per_rim", 500.0))
    if paper_rim_price > 0:
        paper_cost = paper_rim_price / paper_per_rim

    ink_min = _get_cfg_float("ink_cost_min", DEFAULT_CONFIG["ink_cost_min"])
    ink_max = _get_cfg_float("ink_cost_max", DEFAULT_CONFIG["ink_cost_max"])
    legacy_ink_cost = ink_min + (ink_max - ink_min) * t
    yield_ink_cost = _estimate_ink_cost_from_yield(cov_pct, ink_profile)

    if yield_ink_cost is None:
        ink_cost = legacy_ink_cost
    else:
        legacy_floor_ratio = clamp(
            _get_cfg_float("legacy_ink_floor_ratio", DEFAULT_CONFIG["legacy_ink_floor_ratio"]),
            0.0,
            1.0,
        )
        ink_cost = max(yield_ink_cost, legacy_ink_cost * legacy_floor_ratio)

    overhead_min = _get_cfg_float("overhead_min", DEFAULT_CONFIG["overhead_min"])
    overhead_max = _get_cfg_float("overhead_max", DEFAULT_CONFIG["overhead_max"])
    variable_overhead = overhead_min + (overhead_max - overhead_min) * t

    maintenance_reserve = _get_cfg_float("maintenance_reserve_per_page", DEFAULT_CONFIG["maintenance_reserve_per_page"])
    printhead_reserve = _get_cfg_float("printhead_reserve_per_page", DEFAULT_CONFIG["printhead_reserve_per_page"])
    fixed_operational = _estimate_fixed_operational_cost_per_page()

    speed_ipm_color = max(0.1, _get_cfg_float("printer_speed_ipm_color", DEFAULT_CONFIG["printer_speed_ipm_color"]))
    printer_power_watt = max(0.0, _get_cfg_float("printer_power_watt_printing", DEFAULT_CONFIG["printer_power_watt_printing"]))
    electricity_tariff = max(0.0, _get_cfg_float("electricity_tariff_per_kwh", DEFAULT_CONFIG["electricity_tariff_per_kwh"]))
    minutes_per_page = 1.0 / speed_ipm_color
    kwh_per_page = (printer_power_watt / 1000.0) * (minutes_per_page / 60.0)
    electricity_cost = kwh_per_page * electricity_tariff

    printer_price = max(0.0, _get_cfg_float("printer_purchase_price", DEFAULT_CONFIG["printer_purchase_price"]))
    printer_lifetime_pages = max(1.0, _get_cfg_float("printer_lifetime_pages", DEFAULT_CONFIG["printer_lifetime_pages"]))
    depreciation_per_page = printer_price / printer_lifetime_pages

    waste_rate = clamp(_get_cfg_float("waste_rate", DEFAULT_CONFIG["waste_rate"]), 0.0, 0.30)

    base_modal = (
        paper_cost
        + ink_cost
        + variable_overhead
        + maintenance_reserve
        + printhead_reserve
        + electricity_cost
        + depreciation_per_page
        + fixed_operational
    )
    return base_modal * (1.0 + waste_rate)

def compute_file_prices(pages: int, ink_profile: dict[str, float]) -> tuple[float, float, float, float]:
    modal_per_page = estimate_page_modal(ink_profile)
    modal_total = modal_per_page * pages

    min_rate = float(config.get("price_min_per_page", DEFAULT_CONFIG["price_min_per_page"]))
    ideal_rate = float(config.get("price_ideal_per_page", DEFAULT_CONFIG["price_ideal_per_page"]))
    max_rate = float(config.get("price_max_per_page", DEFAULT_CONFIG["price_max_per_page"]))
    use_page_floor = bool(config.get("use_page_floor_pricing", DEFAULT_CONFIG["use_page_floor_pricing"]))

    safe_min = float(config.get("profit_min", config.get("safe_margin_min", DEFAULT_CONFIG["safe_margin_min"])))
    safe_ideal = float(config.get("profit_ideal", config.get("safe_margin_ideal", DEFAULT_CONFIG["safe_margin_ideal"])))
    safe_max = float(config.get("profit_max", config.get("safe_margin_max", DEFAULT_CONFIG["safe_margin_max"])))

    min_total = modal_total * (1.0 + safe_min)
    ideal_total = max(modal_total * (1.0 + safe_ideal), min_total)
    max_total = max(modal_total * (1.0 + safe_max), ideal_total)

    # Optional legacy floor per halaman. Jika dimatikan, harga jadi granular (tidak kelipatan 400/600/800).
    if use_page_floor:
        min_total = max(min_total, pages * min_rate)
        ideal_total = max(ideal_total, pages * ideal_rate, min_total)
        max_total = max(max_total, pages * max_rate, ideal_total)

    return modal_total, min_total, ideal_total, max_total

def compute_pricing(pr_results):
    total_pages = 0
    total_modal = 0.0
    total_min = 0.0
    total_ideal = 0.0
    total_max = 0.0

    print("[DEBUG] --- Per-file cost breakdown ---")
    for idx, (pages, ink_profile) in enumerate(pr_results, start=1):
        subtotal_modal, file_min, file_ideal, file_max = compute_file_prices(pages, ink_profile)
        coverage = float(ink_profile.get("coverage", 0.0))
        print(
            f"[DEBUG] file#{idx}: pages={pages}, coverage={coverage*100:.2f}%, "
            f"c={ink_profile.get('c', 0.0)*100:.2f}%, m={ink_profile.get('m', 0.0)*100:.2f}%, "
            f"y={ink_profile.get('y', 0.0)*100:.2f}%, k={ink_profile.get('k', 0.0)*100:.2f}%, "
            f"modal/subtotal={subtotal_modal:.2f}, min={file_min}, ideal={file_ideal}, max={file_max}"
        )
        # Samakan basis ringkasan dengan tabel:
        # tabel menampilkan 2 desimal per file, jadi total juga dijumlah dari angka 2 desimal per file.
        file_min_2 = round(file_min, 2)
        file_ideal_2 = round(file_ideal, 2)
        file_max_2 = round(file_max, 2)

        total_pages += pages
        total_modal += subtotal_modal
        total_min += file_min_2
        total_ideal += file_ideal_2
        total_max += file_max_2

    setup_fee_min = float(config.get("setup_fee_min", DEFAULT_CONFIG["setup_fee_min"]))
    setup_fee_ideal = float(config.get("setup_fee_ideal", DEFAULT_CONFIG["setup_fee_ideal"]))
    setup_fee_max = float(config.get("setup_fee_max", DEFAULT_CONFIG["setup_fee_max"]))
    total_min += setup_fee_min
    total_ideal += setup_fee_ideal
    total_max += setup_fee_max

    raw_min = float(total_min)
    raw_ideal = float(total_ideal)
    raw_max = float(total_max)

    if bool(config.get("use_minimum_order_guard", DEFAULT_CONFIG["use_minimum_order_guard"])):
        minimum_order_min = float(config.get("minimum_order_min", DEFAULT_CONFIG["minimum_order_min"]))
        minimum_order_ideal = float(config.get("minimum_order_ideal", DEFAULT_CONFIG["minimum_order_ideal"]))
        minimum_order_max = float(config.get("minimum_order_max", DEFAULT_CONFIG["minimum_order_max"]))
        total_min = max(total_min, minimum_order_min)
        total_ideal = max(total_ideal, minimum_order_ideal, total_min)
        total_max = max(total_max, minimum_order_max, total_ideal)

    totals = {
        "total_pages": total_pages,
        "total_modal": float(total_modal),
        "raw_min": float(raw_min),
        "raw_ideal": float(raw_ideal),
        "raw_max": float(raw_max),
        "total_min": float(total_min),
        "total_ideal": float(total_ideal),
        "total_max": float(total_max),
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
        self.root.title("L121 PRO Print Manager")
        self.root.geometry("1120x720")
        self.root.minsize(980, 620)

        self.folder = None
        self.tempdir = tempfile.mkdtemp(prefix="l121_pm_")
        self.pdf_list = []
        self.analysis_results = []
        self.scanned = False
        self.sort_state = {}
        self.total_files = 0
        self.processed_files = 0

        self._setup_style()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

        print(f"[DEBUG] Temp dir: {self.tempdir}")
        try:
            print(f"[DEBUG] Default printer: {win32print.GetDefaultPrinter()}")
        except Exception:
            print("[WARN] Cannot get default printer")

    def _setup_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        base_font = ("Segoe UI", 10)
        style.configure(".", font=base_font)
        style.configure("Title.TLabel", font=("Segoe UI", 20, "bold"))
        style.configure("Subtitle.TLabel", font=("Segoe UI", 10))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Treeview", rowheight=28, font=base_font)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        style.configure("Status.TLabel", font=("Segoe UI", 9))
        style.configure("MetricTitle.TLabel", font=("Segoe UI", 9))
        style.configure("MetricValue.TLabel", font=("Segoe UI", 10, "bold"))
        style.configure("Hint.TLabel", font=("Segoe UI", 9))

    def _build_ui(self):
        frm = ttk.Frame(self.root, padding=14)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(0, weight=1)

        header_wrap = ttk.Frame(frm)
        header_wrap.pack(fill="x", pady=(0, 8))
        header = ttk.Label(header_wrap, text="L121 Professional Print Manager", style="Title.TLabel")
        header.pack(anchor="w")
        subtitle = ttk.Label(
            header_wrap,
            text="Convert DOC/DOCX to PDF, analyze CMYK ink usage, and calculate safe print pricing.",
            style="Subtitle.TLabel",
        )
        subtitle.pack(anchor="w", pady=(2, 0))

        ctl = ttk.LabelFrame(frm, text="Actions")
        ctl.pack(fill="x", pady=6)

        self.btn_select = ttk.Button(ctl, text="Select Folder", command=self._on_select_folder, style="Primary.TButton")
        self.btn_select.pack(side="left", padx=(10, 6), pady=10)

        self.btn_scan = ttk.Button(ctl, text="Scan (Convert + Analyze)", command=self._on_scan, state="disabled", style="Primary.TButton")
        self.btn_scan.pack(side="left", padx=6, pady=10)

        self.btn_print = ttk.Button(ctl, text="Print All", command=self._on_print, state="disabled")
        self.btn_print.pack(side="left", padx=6, pady=10)

        self.btn_props = ttk.Button(ctl, text="Printer Properties", command=self._open_printer_props)
        self.btn_props.pack(side="left", padx=6, pady=10)

        self.folder_label = ttk.Label(
            ctl,
            text="Folder: belum dipilih",
            style="Subtitle.TLabel",
        )
        self.folder_label.pack(side="left", padx=(16, 8), pady=10, fill="x", expand=True)

        lf = ttk.LabelFrame(frm, text="Files (PDF list after conversion)")
        lf.pack(fill="both", expand=True, pady=10)
        lf.columnconfigure(0, weight=1)
        lf.rowconfigure(0, weight=1)

        cols = ("file", "pages", "coverage", "cmyk", "min_price", "ideal_price", "max_price")
        self.tree = ttk.Treeview(lf, columns=cols, show="headings")
        self.tree.grid(row=0, column=0, sticky="nsew")

        headers = {
            "file": "File",
            "pages": "Pages",
            "coverage": "Coverage",
            "cmyk": "CMYK Avg",
            "min_price": "Minimum Aman",
            "ideal_price": "Ideal",
            "max_price": "Maximum",
        }
        for col, title in headers.items():
            self.tree.heading(col, text=title, command=lambda c=col: self._sort_tree(c))

        self.tree.column("file", width=560, minwidth=320, anchor="w")
        self.tree.column("pages", width=80, minwidth=60, anchor="center")
        self.tree.column("coverage", width=95, minwidth=85, anchor="center")
        self.tree.column("cmyk", width=260, minwidth=230, anchor="w")
        self.tree.column("min_price", width=140, minwidth=120, anchor="e")
        self.tree.column("ideal_price", width=140, minwidth=120, anchor="e")
        self.tree.column("max_price", width=140, minwidth=120, anchor="e")
        self.tree.tag_configure("odd", background="#f7f7f7")
        self.tree.tag_configure("even", background="#ffffff")

        scr = ttk.Scrollbar(lf, orient="vertical", command=self.tree.yview)
        scr.grid(row=0, column=1, sticky="ns")
        scr_x = ttk.Scrollbar(lf, orient="horizontal", command=self.tree.xview)
        scr_x.grid(row=1, column=0, sticky="ew")
        self.tree.configure(yscrollcommand=scr.set, xscrollcommand=scr_x.set)

        stats = ttk.LabelFrame(frm, text="Ringkasan")
        stats.pack(fill="x", pady=(2, 8))
        stats.columnconfigure(0, weight=1)
        stats.columnconfigure(1, weight=1)
        stats.columnconfigure(2, weight=1)
        stats.columnconfigure(3, weight=1)
        stats.columnconfigure(4, weight=1)
        stats.columnconfigure(5, weight=1)

        self.metric_values = {}
        metric_defs = [
            ("pages", "Total Pages", "0"),
            ("modal", "Modal Estimasi", "Rp 0"),
            ("min", "Minimum Aman (Detail)", "Rp 0"),
            ("ideal", "Ideal (Detail)", "Rp 0"),
            ("max", "Maximum (Detail)", "Rp 0"),
            ("eta", "ETA Warna", "0m 0dtk"),
        ]
        for idx, (key, title, initial) in enumerate(metric_defs):
            box = ttk.Frame(stats, padding=(10, 8))
            box.grid(row=0, column=idx, sticky="ew")
            ttk.Label(box, text=title, style="MetricTitle.TLabel").pack(anchor="w")
            val_lbl = ttk.Label(box, text=initial, style="MetricValue.TLabel")
            val_lbl.pack(anchor="w", pady=(2, 0))
            self.metric_values[key] = val_lbl

        round_wrap = ttk.LabelFrame(frm, text="Rekomendasi Genap (Visual)")
        round_wrap.pack(fill="x", pady=(0, 8))
        round_wrap.columnconfigure(0, weight=1)
        round_wrap.columnconfigure(1, weight=1)
        round_wrap.columnconfigure(2, weight=1)

        self.rounded_values = {}
        rounded_cards = [
            ("min", "Minimum Aman"),
            ("ideal", "Ideal"),
            ("max", "Maximum"),
        ]
        card_colors = {
            "min": ("#E8F5E9", "#1B5E20"),
            "ideal": ("#E3F2FD", "#0D47A1"),
            "max": ("#FFF3E0", "#E65100"),
        }

        for idx, (key, title) in enumerate(rounded_cards):
            bg, fg = card_colors[key]
            card = tk.Frame(round_wrap, bg=bg, bd=0, highlightthickness=0, padx=12, pady=10)
            card.grid(row=0, column=idx, sticky="ew", padx=6, pady=8)
            tk.Label(card, text=title, bg=bg, fg=fg, font=("Segoe UI", 9, "bold")).pack(anchor="w")
            val = tk.Label(card, text="Rp 0", bg=bg, fg=fg, font=("Segoe UI", 14, "bold"))
            val.pack(anchor="w", pady=(4, 0))
            self.rounded_values[key] = val

        self.rounding_info = ttk.Label(round_wrap, text="Step pembulatan: Rp 500", style="Hint.TLabel")
        self.rounding_info.grid(row=1, column=0, columnspan=3, sticky="w", padx=8, pady=(0, 6))

        prog_wrap = ttk.Frame(frm)
        prog_wrap.pack(fill="x", pady=(2, 0))
        self.progress = ttk.Progressbar(prog_wrap, orient="horizontal", mode="determinate")
        self.progress.pack(side="left", padx=(0, 10), fill="x", expand=True)

        self.status_label = ttk.Label(prog_wrap, text="Siap.", style="Status.TLabel")
        self.status_label.pack(side="left")

    def _sort_tree(self, col):
        reverse = self.sort_state.get(col, False)
        rows = [(self.tree.set(item, col), item) for item in self.tree.get_children("")]

        def parse_value(value):
            if col == "file":
                return value.lower()
            if col == "pages":
                return int(value)
            if col == "coverage":
                return float(value.replace("%", ""))
            if col == "cmyk":
                # sort by total percentage in displayed string
                vals = [v for v in value.replace("C:", "").replace("M:", "").replace("Y:", "").replace("K:", "").replace("%", "").split() if v]
                return sum(float(v) for v in vals) if vals else 0.0
            cleaned = value.replace("Rp", "").strip().replace(".", "").replace(",", ".")
            try:
                return float(cleaned)
            except Exception:
                return 0.0

        rows.sort(key=lambda r: parse_value(r[0]), reverse=reverse)
        for i, (_, item) in enumerate(rows):
            self.tree.move(item, "", i)
            self.tree.item(item, tags=("even" if i % 2 == 0 else "odd",))
        self.sort_state[col] = not reverse

    def _set_scanning_state(self, is_scanning: bool):
        if is_scanning:
            self.btn_select.config(state="disabled")
            self.btn_scan.config(state="disabled")
            self.btn_print.config(state="disabled")
            self.btn_props.config(state="disabled")
        else:
            self.btn_select.config(state="normal")
            self.btn_scan.config(state="normal" if self.folder else "disabled")
            self.btn_print.config(state="normal" if self.scanned else "disabled")
            self.btn_props.config(state="normal")

    def _reset_summary(self):
        self.metric_values["pages"].config(text="0")
        self.metric_values["modal"].config(text="Rp 0")
        self.metric_values["min"].config(text="Rp 0")
        self.metric_values["ideal"].config(text="Rp 0")
        self.metric_values["max"].config(text="Rp 0")
        self.metric_values["eta"].config(text="0m 0dtk")
        self.rounded_values["min"].config(text="Rp 0")
        self.rounded_values["ideal"].config(text="Rp 0")
        self.rounded_values["max"].config(text="Rp 0")
        step = int(config.get("rounding_step", DEFAULT_CONFIG["rounding_step"]))
        self.rounding_info.config(text=f"Step pembulatan: Rp {step:,}".replace(",", "."))
        self.status_label.config(text="Siap.")

    def _set_status(self, text: str):
        self.status_label.config(text=text)

    def _prepare_scan_ui(self, total_files: int):
        self.tree.delete(*self.tree.get_children())
        self.sort_state = {}
        self.progress["maximum"] = total_files
        self.progress["value"] = 0
        self._reset_summary()
        self._set_status(f"Scanning 0/{total_files} file...")

    def _on_select_folder(self):
        folder = filedialog.askdirectory()
        if not folder:
            print("[DEBUG] Folder selection cancelled")
            return
        self.folder = Path(folder)
        print(f"[DEBUG] Folder selected: {self.folder}")
        self.folder_label.config(text=f"Folder: {self.folder}")
        self.btn_scan.config(state="normal")
        self.scanned = False
        self.pdf_list.clear()
        self.analysis_results.clear()
        self.sort_state = {}
        self.tree.delete(*self.tree.get_children())
        self.progress["value"] = 0
        self._reset_summary()
        self.btn_print.config(state="disabled")

    def _on_scan(self):
        if not self.folder:
            messagebox.showwarning("No folder", "Select a folder first.")
            return
        self._set_scanning_state(True)
        self.status_label.config(text="Memulai scan...")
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
                self.root.after(0, self._set_scanning_state, False)
                self.root.after(0, self._set_status, "Tidak ada file yang bisa diproses.")
                return

            n = len(files)
            self.total_files = n
            self.processed_files = 0
            self.pdf_list = []
            self.analysis_results = []
            self.root.after(0, self._prepare_scan_ui, n)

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
                        pdf_path, pages, ink_profile = fut.result()
                    except Exception:
                        pdf_path = None
                        pages, ink_profile = 0, empty_ink_profile()
                        safe_print_exc(prefix="[ERROR] analyze_pdf future except")
                    if pdf_path:
                        self.pdf_list.append(pdf_path)
                        self.analysis_results.append((pages, ink_profile))
                        self.root.after(0, self._insert_tree_row, pdf_path, pages, ink_profile)
                    else:
                        print(f"[WARN] Skipped file due to processing failure: {src}")
                    completed += 1
                    self.root.after(0, self._update_progress, completed, n)
                    print(f"[DEBUG] Progress: {completed}/{n}")

            if not self.analysis_results:
                self.root.after(
                    0,
                    lambda: messagebox.showwarning(
                        "Scan result",
                        "Semua file gagal diproses. Cek terminal untuk detail error.",
                    ),
                )
                self.root.after(0, self._set_scanning_state, False)
                self.root.after(0, self._set_status, "Scan gagal. Cek log terminal.")
                return

            totals = compute_pricing(self.analysis_results)
            self.root.after(0, self._update_summary, totals)
            self.scanned = True
            self.root.after(0, self._set_scanning_state, False)
            self.root.after(0, self._set_status, f"Selesai. {len(self.analysis_results)} file siap diprint.")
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
            self.root.after(0, self._set_scanning_state, False)
            self.root.after(0, self._set_status, "Terjadi error saat scanning.")

    def _format_rp(self, value: float, decimals: int = 0) -> str:
        if decimals <= 0:
            return f"Rp {int(round(value)):,}".replace(",", ".")
        s = f"{float(value):,.{decimals}f}"
        s = s.replace(",", "_").replace(".", ",").replace("_", ".")
        return f"Rp {s}"

    def _update_progress(self, completed: int, total: int):
        self.progress["value"] = completed
        self.status_label.config(text=f"Scanning {completed}/{total} file...")

    def _insert_tree_row(self, pdf_path, pages, ink_profile):
        display_name = Path(pdf_path).name
        _, file_min, file_ideal, file_max = compute_file_prices(pages, ink_profile)
        idx = len(self.tree.get_children(""))
        coverage = float(ink_profile.get("coverage", 0.0))
        c = float(ink_profile.get("c", 0.0)) * 100.0
        m = float(ink_profile.get("m", 0.0)) * 100.0
        y = float(ink_profile.get("y", 0.0)) * 100.0
        k = float(ink_profile.get("k", 0.0)) * 100.0

        self.tree.insert(
            "",
            "end",
            tags=("even" if idx % 2 == 0 else "odd",),
            values=(
                display_name,
                pages,
                f"{coverage*100:.1f}%",
                f"C:{c:.1f}% M:{m:.1f}% Y:{y:.1f}% K:{k:.1f}%",
                self._format_rp(file_min, 2),
                self._format_rp(file_ideal, 2),
                self._format_rp(file_max, 2),
            ),
        )

    def _update_summary(self, totals):
        eta_mins, eta_secs = estimate_color_print_time(totals["total_pages"])
        self.metric_values["pages"].config(text=str(totals["total_pages"]))
        self.metric_values["modal"].config(text=self._format_rp(totals["total_modal"], 2))
        self.metric_values["min"].config(text=self._format_rp(totals["total_min"], 2))
        self.metric_values["ideal"].config(text=self._format_rp(totals["total_ideal"], 2))
        self.metric_values["max"].config(text=self._format_rp(totals["total_max"], 2))
        self.metric_values["eta"].config(text=f"{eta_mins}m {eta_secs}dtk")

        step = int(config.get("rounding_step", DEFAULT_CONFIG["rounding_step"]))
        rounded_min = round_up_to_step(totals["total_min"], step)
        rounded_ideal = round_up_to_step(totals["total_ideal"], step)
        rounded_max = round_up_to_step(totals["total_max"], step)
        self.rounded_values["min"].config(text=self._format_rp(rounded_min))
        self.rounded_values["ideal"].config(text=self._format_rp(rounded_ideal))
        self.rounded_values["max"].config(text=self._format_rp(rounded_max))
        self.rounding_info.config(
            text=f"Step pembulatan: Rp {step:,} (berdasarkan nilai detail di ringkasan)".replace(",", ".")
        )

    def _on_print(self):
        if not self.scanned:
            messagebox.showwarning("Not scanned", "Scan first before printing.")
            return
        self.status_label.config(text="Mengirim job print...")
        try:
            for p in self.pdf_list:
                print(f"[DEBUG] Sending to printer: {p}")
                try:
                    win32api.ShellExecute(0, "print", p, None, ".", 0)
                except Exception:
                    safe_print_exc(prefix=f"[ERROR] ShellExecute failed for {p}")
            self.status_label.config(text="Perintah print sudah dikirim ke printer queue.")
            messagebox.showinfo("Print", "Print commands sent. Check printer queue.")
        except Exception:
            safe_print_exc(prefix="[ERROR] Print routine failed")
            self.status_label.config(text="Printing gagal. Cek terminal untuk detail.")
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
