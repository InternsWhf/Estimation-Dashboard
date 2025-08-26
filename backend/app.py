# app.py — single workbook (4 tables) reader with robust dropdowns,
# History with inputs-first persistence + UI history controls (list/load/delete/export)
#
# Currency setting applies ONLY to "Unit Cost" display (symboled), everything else stays INR.
#
# FORMULAS:
#   Shift cost                = (WHF Shift MOQ - Customer batch qty)
#   Shift Adjustment Cost     = Shift Conversion / Shift cost   (floor at 0 if Shift cost <= 0)
#
#   Package Cost per Piece    = Package Rate * Unit Cost
#   -> This creates a loop (Package depends on Unit Cost and Unit Cost includes Package).
#      We solve it algebraically:
#        Let Base = per-piece cost excluding Freight and Packaging
#        UnitCost = (Base + Freight) / (1 - PackageRate)
#        PackageCost  = PackageRate * UnitCost
#
#   Notes:
#     • If PackageRate is None/blank, packaging is skipped.
#     • If PackageRate >= 1.0 we treat it as a raw multiplier but DO NOT feed it back into UnitCost
#       to avoid runaway values; UnitCost = Base + Freight, PackageCost = PackageRate * UnitCost.
#       (If you know PackageRate is a fraction, keep it <1.)
#
# HISTORY:
#   • Every calculation is appended to ../data/history.csv (no de-dup).
#   • If the CSV is open/locked (Excel), you'll see a clear error message on the page.


import io
import os
import sys
import csv
import uuid
import json
import shutil
import tempfile
import importlib.util
from datetime import datetime
from contextlib import redirect_stdout

from flask import Flask, request, jsonify, render_template, send_file
from flask_cors import CORS
import pandas as pd

# -----------------------------------------------------------------------------
# Paths
# -----------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))          # .../backend
PROJECT_ROOT = os.path.abspath(os.path.join(BASE_DIR, ".."))   # project root
for d in (PROJECT_ROOT, BASE_DIR):
    if d not in sys.path:
        sys.path.insert(0, d)

# Persisted history (master list)
DATA_DIR = os.path.join(PROJECT_ROOT, "data")
HISTORY_CSV = os.path.join(DATA_DIR, "history.csv")

def _ensure_data_dir():
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
    except Exception:
        pass

# -----------------------------------------------------------------------------
# Currency settings (persistent) — used ONLY for Unit Cost display
# -----------------------------------------------------------------------------
CURRENCY_FILE = os.path.join(DATA_DIR, "currency_rates.json")
# INR per 1 unit of each currency
DEFAULT_CURRENCY_INR_PER = {"INR": 1.0, "USD": 83.0, "EURO": 90.0, "GBP": 105.0}
CURRENCY_SYMBOL = {"INR": "₹", "USD": "$", "EURO": "€", "GBP": "£"}

def _load_currency_table():
    _ensure_data_dir()
    if os.path.exists(CURRENCY_FILE):
        try:
            with open(CURRENCY_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                # fill any missing keys with defaults
                for k, v in DEFAULT_CURRENCY_INR_PER.items():
                    data.setdefault(k, v)
                return data
        except Exception:
            pass
    return DEFAULT_CURRENCY_INR_PER.copy()

def _save_currency_table(tbl: dict):
    _ensure_data_dir()
    with open(CURRENCY_FILE, "w", encoding="utf-8") as f:
        json.dump(tbl, f, indent=2)

CURRENCY_INR_PER = _load_currency_table()

# -----------------------------------------------------------------------------
# Locate workbook (accept both names)
MASTER_FILE_CANDIDATES = (
    os.path.join(PROJECT_ROOT, "master_rates.xlsx"),
    os.path.join(BASE_DIR, "master_rates.xlsx"),
    os.path.join(PROJECT_ROOT, "RM Grade Rate and HT Rate Sheet (1).xlsx"),
    os.path.join(BASE_DIR, "RM Grade Rate and HT Rate Sheet (1).xlsx"),
)

def resolve_master_path():
    for p in MASTER_FILE_CANDIDATES:
        if os.path.exists(p):
            return p
    return None

# -----------------------------------------------------------------------------
# Import calculation helpers from more_complex.py
# -----------------------------------------------------------------------------
def _import_more_complex():
    try:
        import more_complex as mc
        return mc
    except Exception:
        pass
    try:
        from backend import more_complex as mc
        return mc
    except Exception:
        pass
    for cand in (os.path.join(PROJECT_ROOT, "more_complex.py"),
                 os.path.join(BASE_DIR, "more_complex.py")):
        if os.path.exists(cand):
            spec = importlib.util.spec_from_file_location("more_complex", cand)
            module = importlib.util.module_from_spec(spec)
            assert spec.loader is not None
            spec.loader.exec_module(module)
            return module
    raise ModuleNotFoundError("more_complex.py not found (place it at project root or backend/).")

mc = _import_more_complex()

# pull helpers (kept for compatibility even if not all are used directly)
calc_yield = mc.calc_yield
calc_rm_cost = mc.calc_rm_cost
calc_flash_cost = mc.calc_flash_cost
calc_net_rm_cost = mc.calc_net_rm_cost
calc_forging_conv_cost = mc.calc_forging_conv_cost
calc_shift_tons = mc.calc_shift_tons
calc_ht_cost = mc.calc_ht_cost
calc_mpisbgr_cost = mc.calc_mpisbgr_cost
calc_total_cost = mc.calc_total_cost
calc_profit = mc.calc_profit
calc_forge_shop_total = mc.calc_forge_shop_total
calc_wci_icc = mc.calc_wci_icc
calc_rejection_rm_conv = mc.calc_rejection_rm_conv
calc_sacrificial_forging_cost = mc.calc_sacrificial_forging_cost
calc_testing = mc.calc_testing
calc_freight_charges = mc.calc_freight_charges
calc_packaging = mc.calc_packaging
calc_die_block_cost_per_kg = mc.calc_die_block_cost_per_kg
calc_total_die_cost = mc.calc_total_die_cost
calc_total_qty_production_capacity = mc.calc_total_qty_production_capacity
calc_die_factor = mc.calc_die_factor
calc_cost_per_piece = mc.calc_cost_per_piece
calc_unit_cost = mc.calc_unit_cost
calc_price_by_currency = mc.calc_price_by_currency
calc_price_per_kg_supply_wt = mc.calc_price_per_kg_supply_wt
calc_process_price_per_kg_output = mc.calc_process_price_per_kg_output
calc_rfq_value_per_year = mc.calc_rfq_value_per_year
calc_rm_per_year = mc.calc_rm_per_year
calc_conv_per_year = mc.calc_conv_per_year
calc_scrap_per_year = mc.calc_scrap_per_year
calc_profit_per_year = mc.calc_profit_per_year
calc_total_income_per_piece = mc.calc_total_income_per_piece
calc_no_of_shift_per_year = mc.calc_no_of_shift_per_year
calc_annual_tons = mc.calc_annual_tons
calc_batch_qty = mc.calc_batch_qty
calc_actual_conversion_basic = mc.calc_actual_conversion_basic
calc_actual_conversion_per_piece = mc.calc_actual_conversion_per_piece
calc_actual_conversion_per_cut_wt = mc.calc_actual_conversion_per_cut_wt
calc_actual_conversion_per_shift = mc.calc_actual_conversion_per_shift
calc_no_of_shift_per_month = mc.calc_no_of_shift_per_month
calc_forging_development_cost = mc.calc_forging_development_cost
calc_total_development_cost = mc.calc_total_development_cost
calc_tdc_inr_add_dev_charges = mc.calc_tdc_inr_add_dev_charges
calc_whf_shift_moq = mc.calc_whf_shift_moq

# -----------------------------------------------------------------------------
# Flask
# -----------------------------------------------------------------------------
app = Flask(
    __name__,
    template_folder=os.path.join(BASE_DIR, "templates"),
    static_folder=os.path.join(BASE_DIR, "static"),
)
CORS(app)

# Fallback dropdowns (replaced by sheet values if available)
FALLBACK_RM_GRADES = [
    "4130","4140","8620","A105","42CrMo4","LF2 CL 1","8630","18CrNiMo6_7","EN 24","EN 19",
    "30CrNiMo8","17-4PH","410","EN 24 T","709M40","817M40","070M55","F22","C45","SA-182 Gr.F1",
    "St52- 3k","4145H","ASTM A516 GR-70","C60","080M40","ASTM A694 F65","ASTM A859 A CL2 F65",
    "F6NM","C45E","LF6 CL 2","4340","F316","1026","A106 Gr B","20MnCr5","EN8","EN9","EN26",
    "EN353","AISI E9310","E4340","1045","E9310H","E4815H","17CrNiMo6","EN-355","1020","EN 36C",
    "INCONNEL 718","INCONNEL 625","F12 CL2","4330"
]
FALLBACK_RM_TYPES = ["CC Bloom", "CC Rolled", "Ingot", "Ingot Rolled", "Ingot Forged"]
FALLBACK_HT_PROCESSES = ["AQDT", "AQT", "H&DA", "H&T", "IA", "Iso Annealing", "N", "NQDT", "NQT", "QT", "SA"]
CURRENCIES = ["INR", "USD", "EURO", "GBP"]
FORGING_UNITS = ["1T","2T","3T","5T","8T","10T","16T","1000T","1600T","2500T","4000T"]
JOB_COMPLEXITIES = ["R1","R2","R3","P1","P2","P3"]

# -----------------------------------------------------------------------------
# Utilities
# -----------------------------------------------------------------------------
def _to_float(x):
    try:
        return float(x)
    except Exception:
        return None

def _norm(s):
    if s is None:
        return ""
    return str(s).strip()

def _norm_key(s):
    s = _norm(s).lower()
    for ch in (" ", "/", "\\", "(", ")", ".", ",", "-"):
        s = s.replace(ch, "")
    s = s.replace("rs/kg", "").replace("rskg", "").replace("rsperkg", "")
    s = s.replace("perkg", "").replace("inrs", "")
    return s

def _parse_percent_like(v):
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        if s.endswith("%"):
            s = s[:-1].strip()
            try:
                return float(s) / 100.0
            except Exception:
                return None
        try:
            f = float(s)
        except Exception:
            return None
        return f/100.0 if f > 1 else f
    try:
        f = float(v)
    except Exception:
        return None
    return f/100.0 if f > 1 else f

# Currency helpers (only for Unit Cost)
def _convert_from_inr(amount_in_inr, currency):
    if amount_in_inr is None:
        return None
    rate = CURRENCY_INR_PER.get(currency, 1.0) or 1.0
    try:
        return round(float(amount_in_inr) / float(rate), 2)
    except Exception:
        return None

def _fmt_money(amount, currency):
    if amount is None or amount == "":
        return ""
    sym = CURRENCY_SYMBOL.get(currency, "")
    return f"{sym}{float(amount):,.2f}"

# ------ soft header reader (required columns must exist; others optional)
def _read_header_table_soft(df, required_map, optional_map=None):
    if optional_map is None:
        optional_map = {}
    raw = df.fillna("").astype(str)
    max_scan = min(120, len(raw))
    for i in range(max_scan):
        row_norm = [_norm_key(x) for x in raw.iloc[i, :].tolist()]
        if not any(row_norm):
            continue
        name_to_idx = {cell: j for j, cell in enumerate(row_norm) if cell}

        def resolve_col(aliases):
            for a in aliases:
                if a in name_to_idx:
                    return name_to_idx[a]
            for a in aliases:
                for key, idx in name_to_idx.items():
                    if a in key:
                        return idx
            return None

        resolved = {}
        for logical, aliases in required_map.items():
            idx = resolve_col(aliases)
            if idx is None:
                break
            resolved[logical] = idx
        else:
            for logical, aliases in optional_map.items():
                idx = resolve_col(aliases)
                if idx is not None:
                    resolved[logical] = idx

            data = df.iloc[i + 1:, :max(resolved.values()) + 1].copy()
            out = pd.DataFrame({logical: data.iloc[:, idx] for logical, idx in resolved.items()})
            for c in out.columns:
                if out[c].dtype == object:
                    out[c] = out[c].astype(str).str.strip()
            out = out.dropna(how="all")
            return out

    return pd.DataFrame()

def _read_any_header_table(df, expected_map):
    raw = df.fillna("").astype(str)
    max_scan = min(60, len(raw))
    for i in range(max_scan):
        row_norm = [_norm_key(x) for x in raw.iloc[i, :].tolist()]
        if not any(row_norm):
            continue

        name_to_idx = {cell: j for j, cell in enumerate(row_norm) if cell}
        col_idx, ok = {}, True
        for logical, aliases in expected_map.items():
            found = None
            for a in aliases:
                if a in name_to_idx:
                    found = name_to_idx[a]
                    break
            if found is None:
                for a in aliases:
                    for key, j in name_to_idx.items():
                        if a in key:
                            found = j
                            break
                    if found is not None:
                        break
            if found is None:
                ok = False
                break
            col_idx[logical] = found

        if not ok:
            continue

        data = df.iloc[i + 1:, :max(col_idx.values()) + 1].copy()
        out = pd.DataFrame({logical: data.iloc[:, idx] for logical, idx in col_idx.items()})
        for c in out.columns:
            if out[c].dtype == object:
                out[c] = out[c].astype(str).str.strip()
        out = out.dropna(how="all")
        return out
    return pd.DataFrame()

def _first_numeric_under_header(df: pd.DataFrame, header_names):
    if df is None or df.empty:
        return None
    targets = [_norm_key(h) for h in header_names]
    colmap = {c: _norm_key(c) for c in df.columns}
    inv = {v: k for k, v in colmap.items()}
    for t in targets:
        if t in inv:
            col = inv[t]
            ser = pd.to_numeric(df[col], errors="coerce").dropna()
            if not ser.empty:
                return float(ser.iloc[0])
    return None

def _scan_cutting_rate(path):
    if not path or not os.path.exists(path):
        return None
    xl = pd.ExcelFile(path)
    header_variants = [
        "Cutting rate RS/Kg", "Cutting rate (RS/Kg)", "Cutting Rate Rs/Kg",
        "CuttingrateRS/Kg", "Cutting Rate", "Cutting Rs/Kg", "Cutting rs/kg"
    ]
    for sheet in xl.sheet_names:
        try:
            df = pd.read_excel(xl, sheet_name=sheet)
        except Exception:
            continue
        rate = _first_numeric_under_header(df, header_variants)
        if rate is not None:
            return rate
    return None

def _as_decimal(v):
    if v is None:
        return None
    try:
        f = float(v)
        return f/100.0 if f > 1 else f
    except Exception:
        return None

# -----------------------------------------------------------------------------
# Output schema (used both for UI and history ordering)
# -----------------------------------------------------------------------------
OUTPUT_ORDER = [
    "Customer name",
    "Part Number",
    "Drawing Number",
    "Part Description",
    "Category",
    "CUSTOMER RFQ Qty / Annual",
    "Annual Tons ( Tons )",
    "Customer Batch Qty ( Pcs )",
    "Batch Qty. Weight ( Kg )",
    "WHF Shift MOQ ( Pcs )",
    "Job Complexity",
    "Net Weight ( Kg )",
    "Yield",
    "Cut Weight ( Kg )",
    "Input Weight ( Kg )",
    "Section",
    "Raw Material Grade",
    "Raw Material Type",
    "Raw Material Rate (Rs/Kg )",
    "Raw Material Cost ( Rs/Pcs )",
    "Flash Scrap Rate (Rs/Kg )",
    "Flash Cost ( Rs/Pcs )",
    "Net Raw Material Cost ( Rs/Pcs )",
    "Cutting Rate (Rs/Kg )",
    "Cutting Cost ( Rs/Pcs )",
    "Forging Unit",
    "Forging Conversion Rate (Rs/Kg )",
    "Forging Conversion Cost ( Rs/Pcs )",
    "Cycle Time ( secs )",
    "Shift Output ( Tons )",
    "Heat Treatment Process",
    "Heat Treatment Rate (Rs/Kg )",
    "Heat Treatment Cost ( Rs/Pcs )",
    "MPI/SB/GR Rate (Rs/Kg )",
    "MPI/SB/GR Cost ( Rs/Pcs )",
    "Total ( Rs/Pcs )",
    "Profit /WCI/ICC %",
    "Profit on Total ( Rs/Pcs )",
    "Forge Shop Total ( Rs/Pcs )",
    "Die Factor ( Rs/Pcs )",
    "WCI / ICC ( Rs/Pcs )",
    "Rejection on Raw Material & Conversion ( Rs/Pcs )",
    "Pieces per Lot ( Pcs )",
    "Package Rate (Rs/Kg )",
    "Package Cost per Piece ( Rs/Pcs )",
    "Freight Charge (Rs/Kg )",
    "Freight Charge ( Rs/Pcs )",

    # NEW fields
    "Shift Conversion ( Rs )",
    "Shift Adjustment Cost ( Rs/Pcs )",

    "Unit Cost",  # symbolized in chosen currency
    "Currency",
    "Price per Piece ( Rs/Pcs )",
    "RFQ Value per Year ( Rs )",
    "Raw Material per Year ( Rs )",
    "Conversion per Year ( Rs )",
    "Scrap per Year ( Rs )",
    "Heat Treatment per Year ( Rs )",
    "Profit per Year ( Rs )",
    "Forging Development Cost ( Rs )",
    "Gross Profit ( Rs/Pcs )",
]

# Input keys we want to persist (raw payload names)
INPUT_KEYS = [
    "customer_name", "part_number", "drawing_number", "part_description", "category",
    "currency", "forging_unit", "job_complexity", "rm_grade", "rm_type",
    "rfq_qty_annual", "customer_batch_qty", "freight_rate",
    "profit_percent", "ht_process", "pkg_toggle",
    "net_wt", "section",
]

# Columns shown in exported History (NO "Section" and NO "WCI / ICC")
EXPORT_COLUMNS = [
    "timestamp",
    "Customer name","Part Number","Drawing Number","Part Description","Category",
    "CUSTOMER RFQ Qty / Annual","Annual Tons ( Tons )","Customer Batch Qty ( Pcs )","Batch Qty. Weight ( Kg )","WHF Shift MOQ ( Pcs )",
    "Job Complexity","Net Weight ( Kg )","Yield","Cut Weight ( Kg )","Input Weight ( Kg )",
    "Raw Material Grade","Raw Material Type","Raw Material Rate (Rs/Kg )","Raw Material Cost ( Rs/Pcs )","Flash Scrap Rate (Rs/Kg )","Flash Cost ( Rs/Pcs )","Net Raw Material Cost ( Rs/Pcs )",
    "Cutting Rate (Rs/Kg )","Cutting Cost ( Rs/Pcs )","Forging Unit","Forging Conversion Rate (Rs/Kg )","Forging Conversion Cost ( Rs/Pcs )",
    "Cycle Time ( secs )","Shift Output ( Tons )","Heat Treatment Process","Heat Treatment Rate (Rs/Kg )","Heat Treatment Cost ( Rs/Pcs )","MPI/SB/GR Rate (Rs/Kg )",
    "MPI/SB/GR Cost ( Rs/Pcs )","Total ( Rs/Pcs )","Profit /WCI/ICC %","Profit on Total ( Rs/Pcs )","Forge Shop Total ( Rs/Pcs )","Die Factor ( Rs/Pcs )",
    "Rejection on Raw Material & Conversion ( Rs/Pcs )","Pieces per Lot ( Pcs )","Package Rate (Rs/Kg )","Package Cost per Piece ( Rs/Pcs )",
    "Freight Charge (Rs/Kg )","Freight Charge ( Rs/Pcs )",

    # NEW exports
    "Shift Conversion ( Rs )","Shift Adjustment Cost ( Rs/Pcs )",

    "Unit Cost","Currency","Price per Piece ( Rs/Pcs )",
    "RFQ Value per Year ( Rs )","Raw Material per Year ( Rs )","Conversion per Year ( Rs )","Scrap per Year ( Rs )","Heat Treatment per Year ( Rs )",
    "Profit per Year ( Rs )","Forging Development Cost ( Rs )","Gross Profit ( Rs/Pcs )"
]

# -----------------------------------------------------------------------------
# Workbook readers (4 logical tables)
# -----------------------------------------------------------------------------
def read_master_book(path):
    if not path or not os.path.exists(path):
        raise FileNotFoundError("master_rates.xlsx not found.")

    xls = pd.ExcelFile(path)

    # 1) RM + HT (often same sheet; use first sheet)
    rmht_sheet = xls.sheet_names[0]
    rmht_raw = pd.read_excel(xls, sheet_name=rmht_sheet, header=None)

    rm_expected = {
        "RM Grade": ["rmgrade", "grade"],
        "RM Type": ["rmtype", "type"],
        "RM Rate (Rs/kg)": ["rmrate(rskg)", "rmrate", "rate(rskg)", "rate"],
    }
    ht_expected = {
        "RM Grade": ["rmgrade", "grade", "heattreatment"],
        "HT Process": ["htprocess", "process"],
        "HT Rate (Rs/kg)": ["htrate(rskg)", "htrate", "rskg", "rs/kg", "rate"],
    }
    rm_rows = _read_any_header_table(rmht_raw, rm_expected)
    ht_rows = _read_any_header_table(rmht_raw, ht_expected)

    # 2) Input Data 1 — Job Complexity
    jc_rows = pd.DataFrame()
    for name in xls.sheet_names:
        key = _norm_key(name)
        if "input" in key and "1" in key:
            jc_raw = pd.read_excel(xls, sheet_name=name, header=None)
            jc_required = {"Job Complexity": ["jobcomplexity", "complexity", "job"]}
            jc_optional = {
                "Yield": ["yield", "yeild", "yield%", "yeild%"],
                "Rejection": ["rejection", "rejectiononrm&conversion"],
                "Cut Weight %": ["cutweight%", "cutweight", "cutwt%", "cutwtpercent"],
            }
            jc_rows = _read_header_table_soft(jc_raw, jc_required, jc_optional)
            break

    # 3) Input Data 2 — Forging Unit (+ dev-cost columns + Shift Conversion)
    fu_rows = pd.DataFrame()
    for name in xls.sheet_names:
        key = _norm_key(name)
        if "input" in key and "2" in key:
            fu_raw = pd.read_excel(xls, sheet_name=name, header=None)
            fu_required = {"Forging Unit": ["forgingunit", "press", "hammer"]}
            fu_optional = {
                "Cycle Time": ["cycletime", "cyclet", "cycletimesecs", "cycletime,secs"],
                "Forging Conversion Cost": [
                    "forgingconversioncost","forgingconversion","conv","conversion",
                    "forgingconversionrskg","forgingconversionrs/kg"
                ],
                "MPI/SB/GR Rate": [
                    "mpisbgrrate","mpisbgr","mpi/sb/grrate",
                    "mpisbgrraterskg","mpi/sb/grraters/kg"
                ],
                "Pkg": ["pkg","packaging","pkgrskg","pkgrs/kg"],
                "Testing Charges per HT lot": ["testingchargesperhtlot","testingperlot","testingcharges"],
                "WCI/ICC rate": ["wci/iccrate","wciicc","wciiccrate","wciicc rate"],
                "NDT rate": ["ndtrate","ndt","ndt rate","othertestingndtrate"],
                "Sacrificial Forging Rate": ["sacrificialforgingrate","sacrificialrate"],
                "Cutting": ["cutting","cuttingrate","cuttingrskg","cuttingrs/kg"],
                "Freight Charge": ["freightcharge","freightrate","freight"],
                "Die Cost": ["diecost","die cost"],
                "Block Size": ["blocksize","block size"],
                "Sampling Charges": ["samplingcharges","sampling","sampletryout","samples","sample"],
                "Die Factor": ["diefactor","die factor"],
                "Other Costs": ["othercosts","others"],
                "Sizing": ["sizing"], "Sinking": ["sinking"], "Tooling": ["tooling"], "Samples": ["samples","sample"],

                # NEW column aliases
                "Shift Conversion": ["shiftconversion","shift conv","shiftconversionpcs","shift conversion"],
            }
            fu_rows = _read_header_table_soft(fu_raw, fu_required, fu_optional)
            break

    # 4) Flash Rate (optional)
    flash_rows = pd.DataFrame()
    for name in xls.sheet_names:
        if "flash" in _norm_key(name):
            fl_raw = pd.read_excel(xls, sheet_name=name, header=None)
            flash_expected = {
                "Material": ["material", "family", "type"],
                "Flash Rate (Rs/kg)": ["flashrate(rskg)", "flashrate", "rate", "scraprate", "scrap(rskg)"],
            }
            flash_rows = _read_any_header_table(fl_raw, flash_expected)
            break

    def numify(df, cols):
        if df is None or df.empty:
            return df
        for c in cols:
            if c in df.columns:
                df[c] = pd.to_numeric(df[c], errors="coerce")
        return df

    rm_rows = numify(rm_rows, ["RM Rate (Rs/kg)"])
    ht_rows = numify(ht_rows, ["HT Rate (Rs/kg)"])

    if jc_rows is not None and not jc_rows.empty:
        if "Yield" in jc_rows.columns:
            jc_rows["Yield"] = jc_rows["Yield"].apply(_parse_percent_like)
        if "Rejection" in jc_rows.columns:
            jc_rows["Rejection"] = pd.to_numeric(jc_rows["Rejection"], errors="coerce")
        if "Cut Weight %" in jc_rows.columns:
            jc_rows["Cut Weight %"] = jc_rows["Cut Weight %"].apply(_parse_percent_like)

    fu_rows = numify(fu_rows, [
        "Cycle Time","Die Cost","Block Size","Sampling Charges",
        "MPI/SB/GR Rate","Forging Conversion Cost","Die Factor","Other Costs",
        "Pkg","Cutting","Testing Charges per HT lot","WCI/ICC rate","NDT rate",
        "Sacrificial Forging Rate","Freight Charge","Sizing","Sinking","Tooling","Samples",
        "Shift Conversion"  # NEW
    ])
    flash_rows = numify(flash_rows, ["Flash Rate (Rs/kg)"])

    return rm_rows, ht_rows, jc_rows, fu_rows, flash_rows

# -----------------------------------------------------------------------------
# Dropdown options from sheet (with fallbacks)
# -----------------------------------------------------------------------------
def get_dropdown_options():
    rm_grades, rm_types, ht_procs = set(), set(), set()
    path = resolve_master_path()
    if path:
        try:
            rm_rows, ht_rows, _, _, _ = read_master_book(path)
            if rm_rows is not None and not rm_rows.empty:
                rm_grades.update(rm_rows["RM Grade"].dropna().astype(str).str.strip().tolist())
                if "RM Type" in rm_rows.columns:
                    rm_types.update(rm_rows["RM Type"].dropna().astype(str).str.strip().tolist())
            if ht_rows is not None and not ht_rows.empty and "HT Process" in ht_rows.columns:
                ht_procs.update(ht_rows["HT Process"].dropna().astype(str).str.strip().tolist())
        except Exception:
            pass
    rg = sorted(rm_grades) if rm_grades else FALLBACK_RM_GRADES
    rt = sorted(rm_types) if rm_types else FALLBACK_RM_TYPES
    hp = sorted(ht_procs) if ht_procs else FALLBACK_HT_PROCESSES
    return rg, rt, hp

# -----------------------------------------------------------------------------
# Value pickers & helpers
# -----------------------------------------------------------------------------
def pick_rm_rate(rm_rows, rm_grade, rm_type):
    if rm_rows is None or rm_rows.empty:
        return None
    df = rm_rows.copy()
    df["RM Grade"] = df["RM Grade"].astype(str).str.strip()
    df["RM Type"] = df["RM Type"].astype(str).str.strip()
    hit = df[(df["RM Grade"].str.lower() == _norm(rm_grade).lower()) &
             (df["RM Type"].str.lower() == _norm(rm_type).lower())]
    if hit.empty:
        return None
    return _to_float(hit.iloc[0]["RM Rate (Rs/kg)"])

def pick_first_ht_process_for_grade(ht_rows, rm_grade):
    if ht_rows is None or ht_rows.empty:
        return None
    df = ht_rows.copy()
    df["RM Grade"] = df["RM Grade"].astype(str).str.strip()
    hit = df[df["RM Grade"].str.lower() == _norm(rm_grade).lower()]
    if hit.empty:
        return None
    return str(hit.iloc[0]["HT Process"])

def pick_ht_rate(ht_rows, rm_grade, ht_process):
    if ht_rows is None or ht_rows.empty:
        return None
    df = ht_rows.copy()
    df["RM Grade"] = df["RM Grade"].astype(str).str.strip()
    df["HT Process"] = df["HT Process"].astype(str).str.strip()
    hit = df[(df["RM Grade"].str.lower() == _norm(rm_grade).lower()) &
             (df["HT Process"].str.lower() == _norm(ht_process).lower())]
    if hit.empty:
        return None
    return _to_float(hit.iloc[0]["HT Rate (Rs/kg)"])

def pick_job_complexity_row(jc_rows, jc):
    if jc_rows is None or jc_rows.empty:
        return {}
    df = jc_rows.copy()
    df["Job Complexity"] = df["Job Complexity"].astype(str).str.strip()
    hit = df[df["Job Complexity"].str.lower() == _norm(jc).lower()]
    return hit.iloc[0].to_dict() if not hit.empty else {}

def pick_forging_unit_row(fu_rows, fu):
    if fu_rows is None or fu_rows.empty:
        return {}
    df = fu_rows.copy()
    df["Forging Unit"] = df["Forging Unit"].astype(str).str.strip()
    hit = df[df["Forging Unit"].str.lower() == _norm(fu).lower()]
    return hit.iloc[0].to_dict() if not hit.empty else {}

def pick_flash_rate(flash_rows, rm_grade):
    if flash_rows is not None and not flash_rows.empty:
        df = flash_rows.copy()
        g = _norm_key(rm_grade)
        is_st = any(k in g for k in ("f3", "ss", "stainless", "inconel", "ph"))
        material_key = "stainless" if is_st else "carbon"
        if "Material" in df.columns:
            hit = df[df["Material"].astype(str).str.lower().str.contains(material_key)]
            if not hit.empty and "Flash Rate (Rs/kg)" in hit.columns:
                return _to_float(hit.iloc[0]["Flash Rate (Rs/kg)"])
    g = _norm_key(rm_grade)
    is_st = any(k in g for k in ("f3", "ss", "stainless", "inconel", "ph"))
    return 100.0 if is_st else 30.0

def maybe(fn, *args):
    if any(a is None for a in args):
        return None
    try:
        return fn(*args)
    except Exception:
        return None

# -----------------------------------------------------------------------------
# Core compute
# -----------------------------------------------------------------------------
def compute_from_inputs(payload):
    master = resolve_master_path()
    if not master:
        raise FileNotFoundError("master_rates.xlsx not found at project root or backend/.")

    rm_rows, ht_rows, jc_rows, fu_rows, flash_rows = read_master_book(master)

    # Inputs
    net_wt = _to_float(payload.get("net_wt"))
    section = _to_float(payload.get("section"))  # optional
    currency = _norm(payload.get("currency") or "INR")
    forging_unit = _norm(payload.get("forging_unit"))
    job_complexity = _norm(payload.get("job_complexity"))
    rm_grade = _norm(payload.get("rm_grade"))
    rm_type = _norm(payload.get("rm_type"))
    ht_process_in = _norm(payload.get("ht_process"))
    profit_percent_manual = _to_float(payload.get("profit_percent"))
    pkg_toggle = (_norm(payload.get("pkg_toggle") or "yes").lower() == "yes")

    # Customer meta fields (manual)
    customer_name = _norm(payload.get("customer_name"))
    part_number = _norm(payload.get("part_number"))
    drawing_number = _norm(payload.get("drawing_number"))
    part_description = _norm(payload.get("part_description"))
    category = _norm(payload.get("category"))

    # Additional manual fields
    freight_rate_manual = _to_float(payload.get("freight_rate"))
    customer_rfq_qty = _to_float(payload.get("rfq_qty_annual"))
    customer_batch_qty = _to_float(payload.get("customer_batch_qty"))
    if customer_batch_qty is None:
        # Default to 0 to ensure Shift Adjustment Cost can be computed
        customer_batch_qty = 0.0

    # Picks from sheets
    rm_rate = pick_rm_rate(rm_rows, rm_grade, rm_type)

    # Auto-pick HT process if not supplied
    ht_process = ht_process_in if ht_process_in else (pick_first_ht_process_for_grade(ht_rows, rm_grade) or "")
    ht_rate = pick_ht_rate(ht_rows, rm_grade, ht_process) if ht_process else None

    # Job-complexity row (Yield / Rejection)
    jc = pick_job_complexity_row(jc_rows, job_complexity)
    yield_decimal = _parse_percent_like(jc.get("Yield"))
    rejection_rate = _as_decimal(_to_float(jc.get("Rejection")))

    # From FU sheet
    fu = pick_forging_unit_row(fu_rows, forging_unit)
    cycle_time = _to_float(fu.get("Cycle Time"))
    mpisbgr_rate = _to_float(fu.get("MPI/SB/GR Rate"))
    conv_rate = _to_float(fu.get("Forging Conversion Cost"))     # per Kg
    die_factor_sheet = _to_float(fu.get("Die Factor"))
    pkg_rate_sheet = _to_float(fu.get("Pkg"))
    testing_per_lot = _to_float(fu.get("Testing Charges per HT lot"))
    wci_icc_rate = _as_decimal(_to_float(fu.get("WCI/ICC rate")))
    ndt_rate = _to_float(fu.get("NDT rate"))                     # Rs/kg
    sacrificial_rate = _as_decimal(_to_float(fu.get("Sacrificial Forging Rate")))
    freight_rate_sheet = _to_float(fu.get("Freight Charge"))
    shift_conversion = _to_float(fu.get("Shift Conversion"))     # NEW

    # Dev-cost constituents (treat missing as 0)
    die_cost = _to_float(fu.get("Die Cost")) or 0.0
    sizing = _to_float(fu.get("Sizing")) or 0.0
    sinking = _to_float(fu.get("Sinking")) or 0.0
    tooling = _to_float(fu.get("Tooling")) or 0.0
    samples = _to_float(fu.get("Samples")) or 0.0
    forging_development_cost = die_cost + sizing + sinking + tooling + samples

    # Cutting rate: workbook-wide scan → fallback to FU sheet's "Cutting"
    cutting_rate_scan = _scan_cutting_rate(master)
    cutting_rate = cutting_rate_scan if cutting_rate_scan is not None else _to_float(fu.get("Cutting"))

    # Flash/Scrap rate (auto)
    flash_scrap_rate_rs = pick_flash_rate(flash_rows, rm_grade)

    # Profit % (dropdown incl. 5/7/8/etc.)
    profit_percent_used = 0.10
    if profit_percent_manual is not None:
        profit_percent_used = _as_decimal(profit_percent_manual) or 0.10

    # Weights/capacity — FINAL formulas
    cut_wt = None
    if net_wt is not None and yield_decimal not in (None, 0):
        cut_wt = round(net_wt / yield_decimal, 2)

    input_wt = round(cut_wt * 1.05, 2) if cut_wt is not None else None

    whf_shift_moq = (None if not cycle_time or cycle_time <= 0
                     else round(21600.0 / cycle_time, 2))

    # shift_tons
    shift_tons = (None if (not cycle_time or cycle_time <= 0 or cut_wt is None)
                  else round(((21600.0 / cycle_time) * cut_wt) / 1000.0, 4))

    # No. of pieces in one lot = (21600 / cycle_time)
    pieces_per_lot = (None if (not cycle_time or cycle_time <= 0)
                      else round(21600.0 / cycle_time, 4))

    # Batch qty. Wt. (kg) = customer_batch_qty × cut_wt
    batch_qty_weight = None
    if customer_batch_qty is not None and cut_wt is not None:
        batch_qty_weight = round(customer_batch_qty * cut_wt, 2)

    # Annual Tons = (rfq_qty_annual × cut_wt) / 1000
    annual_tons = None
    if customer_rfq_qty is not None and cut_wt is not None:
        annual_tons = round((customer_rfq_qty * cut_wt) / 1000.0, 4)

    # Calculations (INR)
    rm_cost_val = (None if (input_wt is None or rm_rate is None)
                   else round(input_wt * rm_rate, 2))

    flash_cost = None
    if input_wt is not None and net_wt is not None and flash_scrap_rate_rs is not None:
        flash_cost = round((input_wt - net_wt) * 0.8 * flash_scrap_rate_rs, 2)

    net_rm_cost = (None if (rm_cost_val is None or flash_cost is None)
                   else round(rm_cost_val - flash_cost, 2))

    cutting = (None if (cut_wt is None or cutting_rate is None)
               else round(cut_wt * cutting_rate, 2))

    forging_conv_cost = (None if (cut_wt is None or conv_rate is None)
                         else round(cut_wt * conv_rate, 2))

    ht_cost_val = (None if (net_wt is None or ht_rate is None)
                   else round(net_wt * ht_rate, 2))

    mpisbgr_cost = (None if (net_wt is None or mpisbgr_rate is None)
                    else round(net_wt * mpisbgr_rate, 2))

    total_cost = None
    if all(v is not None for v in (net_rm_cost, cutting, forging_conv_cost, ht_cost_val, mpisbgr_cost)):
        total_cost = round(net_rm_cost + cutting + forging_conv_cost + ht_cost_val + mpisbgr_cost, 2)

    profit = (None if (total_cost is None or profit_percent_used is None)
              else round(total_cost * profit_percent_used, 2))

    forge_shop_total = (None if (total_cost is None or profit is None)
                        else round(total_cost + profit, 2))

    wci_icc = (None if (forge_shop_total is None or wci_icc_rate is None)
               else round(forge_shop_total * wci_icc_rate, 2))

    rejection_rm_conv = (None if (forge_shop_total is None or rejection_rate is None)
                         else round(forge_shop_total * rejection_rate, 2))

    sacrificial_cost = (None if (total_cost is None or sacrificial_rate is None)
                        else round(total_cost * sacrificial_rate, 2))

    # Testing: per-lot charge divided by pieces in lot (cap by customer batch qty)
    testing = None
    if testing_per_lot is not None and pieces_per_lot not in (None, 0):
        denom = min(pieces_per_lot, customer_batch_qty) if customer_batch_qty else pieces_per_lot
        if denom:
            testing = round(testing_per_lot / denom, 2)

    ndt_cost = (None if (ndt_rate is None or net_wt is None) else round(ndt_rate * net_wt, 2))

    # Freight
    freight_rate = freight_rate_manual if freight_rate_manual is not None else freight_rate_sheet
    freight_charges = (None if (freight_rate is None or net_wt is None)
                       else round(freight_rate * net_wt, 2))

    die_factor = die_factor_sheet if die_factor_sheet is not None else 0.0

    # NEW: Shift Adjustment Cost
    # Shift cost = (WHF Shift MOQ - Customer batch qty)
    # Shift Adjustment Cost = Shift Conversion / Shift cost
    shift_adjustment_cost = None
    if whf_shift_moq is not None and customer_batch_qty is not None:
        shift_cost = whf_shift_moq - customer_batch_qty
        if shift_cost <= 0:
            shift_adjustment_cost = 0.0
        elif shift_conversion not in (None, 0):
            try:
                shift_adjustment_cost = round(float(shift_conversion) / float(shift_cost), 2)
            except Exception:
                shift_adjustment_cost = None

    # ---------------- Packaging (NEW formula) & Unit Cost (algebraic solution) ----------------
    # Base (per-piece) excluding Freight and Packaging:
    base_core = None
    if forge_shop_total is not None:
        base_core = round(
            (forge_shop_total or 0)
            + (die_factor or 0)
            + (wci_icc or 0)
            + (rejection_rm_conv or 0)
            + (sacrificial_cost or 0)
            + (testing or 0)
            + (ndt_cost or 0)
            + (shift_adjustment_cost or 0),
            2
        )

    unit_cost_inr = None
    packaging = None
    pkg_rate = pkg_rate_sheet if pkg_toggle else None

    if base_core is not None and freight_charges is not None:
        if pkg_toggle and (pkg_rate is not None):
            try:
                if 0 <= float(pkg_rate) < 1.0:
                    # algebraic solution
                    unit_cost_inr = round((base_core + freight_charges) / (1.0 - float(pkg_rate)), 2)
                    packaging = round(float(pkg_rate) * unit_cost_inr, 2)
                else:
                    # guard heavy rates: no feedback
                    unit_cost_inr = round(base_core + freight_charges, 2)
                    packaging = round(float(pkg_rate) * unit_cost_inr, 2)
            except Exception:
                unit_cost_inr = round(base_core + freight_charges, 2)
                packaging = None
        else:
            unit_cost_inr = round(base_core + freight_charges, 2)
            packaging = None
    # ------------------------------------------------------------------------------------------

    # Unit Cost: show in selected currency with symbol, ONLY this field
    unit_cost_disp = _fmt_money(_convert_from_inr(unit_cost_inr, currency), currency) if unit_cost_inr is not None else ""

    # Keep "Price per Piece" in INR (no symbol)
    price_per_piece_selected = unit_cost_inr

    # Yearly rollups (INR)
    rfq_val_year = (None if (unit_cost_inr is None or customer_rfq_qty is None) else round(unit_cost_inr * customer_rfq_qty, 2))
    rm_year = (None if (net_rm_cost is None or customer_rfq_qty is None) else round(net_rm_cost * customer_rfq_qty, 2))
    conv_year = (None if (forging_conv_cost is None or customer_rfq_qty is None) else round(forging_conv_cost * customer_rfq_qty, 2))
    scrap_year = (None if (flash_cost is None or customer_rfq_qty is None) else round(flash_cost * customer_rfq_qty, 2))
    profit_year = (None if (profit is None or customer_rfq_qty is None) else round(profit * customer_rfq_qty, 2))
    ht_year = (None if (ht_cost_val is None or customer_rfq_qty is None) else round(ht_cost_val * customer_rfq_qty, 2))

    def B(x):
        return "" if x is None else x

    # Gross Profit (displayed last) – keep INR logic
    gross_profit = None
    if unit_cost_inr is not None:
        gp_rm = net_rm_cost or 0
        gp_conv = forging_conv_cost or 0
        gp_ht = ht_cost_val or 0
        gp_freight = freight_charges or 0
        gp_pkg = packaging or 0
        try:
            gross_profit = round(unit_cost_inr - (gp_rm + gp_conv + gp_ht + gp_freight + gp_pkg), 2)
        except Exception:
            gross_profit = None

    # Build results dict in OUTPUT_ORDER (everything INR except Unit Cost)
    results = {
        "Customer name": B(customer_name),
        "Part Number": B(part_number),
        "Drawing Number": B(drawing_number),
        "Part Description": B(part_description),
        "Category": B(category),
        "CUSTOMER RFQ Qty / Annual": B(customer_rfq_qty),
        "Annual Tons ( Tons )": B(annual_tons),
        "Customer Batch Qty ( Pcs )": B(customer_batch_qty),
        "Batch Qty. Weight ( Kg )": B(batch_qty_weight),
        "WHF Shift MOQ ( Pcs )": B(whf_shift_moq),
        "Job Complexity": B(job_complexity),
        "Net Weight ( Kg )": B(net_wt),
        "Yield": B(yield_decimal),
        "Cut Weight ( Kg )": B(cut_wt),
        "Input Weight ( Kg )": B(input_wt),
        "Section": B(section),
        "Raw Material Grade": B(rm_grade),
        "Raw Material Type": B(rm_type),
        "Raw Material Rate (Rs/Kg )": B(rm_rate),
        "Raw Material Cost ( Rs/Pcs )": B(rm_cost_val),
        "Flash Scrap Rate (Rs/Kg )": B(flash_scrap_rate_rs),
        "Flash Cost ( Rs/Pcs )": B(flash_cost),
        "Net Raw Material Cost ( Rs/Pcs )": B(net_rm_cost),
        "Cutting Rate (Rs/Kg )": B(cutting_rate),
        "Cutting Cost ( Rs/Pcs )": B(cutting),
        "Forging Unit": B(forging_unit),
        "Forging Conversion Rate (Rs/Kg )": B(conv_rate),
        "Forging Conversion Cost ( Rs/Pcs )": B(forging_conv_cost),
        "Cycle Time ( secs )": B(cycle_time),
        "Shift Output ( Tons )": B(shift_tons),
        "Heat Treatment Process": B(ht_process),
        "Heat Treatment Rate (Rs/Kg )": B(ht_rate),
        "Heat Treatment Cost ( Rs/Pcs )": B(ht_cost_val),
        "MPI/SB/GR Rate (Rs/Kg )": B(mpisbgr_rate),
        "MPI/SB/GR Cost ( Rs/Pcs )": B(mpisbgr_cost),
        "Total ( Rs/Pcs )": B(total_cost),
        "Profit /WCI/ICC %": B(profit_percent_used),
        "Profit on Total ( Rs/Pcs )": B(profit),
        "Forge Shop Total ( Rs/Pcs )": B(forge_shop_total),
        "Die Factor ( Rs/Pcs )": B(die_factor),
        "WCI / ICC ( Rs/Pcs )": B(wci_icc),
        "Rejection on Raw Material & Conversion ( Rs/Pcs )": B(rejection_rm_conv),
        "Pieces per Lot ( Pcs )": B(pieces_per_lot),
        "Package Rate (Rs/Kg )": B(None if not pkg_toggle else (pkg_rate or None)),
        "Package Cost per Piece ( Rs/Pcs )": B(None if not pkg_toggle else (packaging or None)),
        "Freight Charge (Rs/Kg )": B(freight_rate),
        "Freight Charge ( Rs/Pcs )": B(freight_charges),

        # NEW
        "Shift Conversion ( Rs )": B(shift_conversion),
        "Shift Adjustment Cost ( Rs/Pcs )": B(shift_adjustment_cost),

        "Unit Cost": B(unit_cost_disp),  # ONLY value with currency conversion + symbol
        "Currency": B(currency),
        "Price per Piece ( Rs/Pcs )": B(price_per_piece_selected),
        "RFQ Value per Year ( Rs )": B(rfq_val_year),
        "Raw Material per Year ( Rs )": B(rm_year),
        "Conversion per Year ( Rs )": B(conv_year),
        "Scrap per Year ( Rs )": B(scrap_year),
        "Heat Treatment per Year ( Rs )": B(ht_year),
        "Profit per Year ( Rs )": B(profit_year),
        "Forging Development Cost ( Rs )": B(forging_development_cost),
        "Gross Profit ( Rs/Pcs )": B(gross_profit),
    }

    # Terminal log
    buf = io.StringIO()
    with redirect_stdout(buf):
        print("=== INPUT SUMMARY ===")
        for k in [
            "Customer name","Part Number","Drawing Number","Part Description","Category",
            "Net Weight ( Kg )","Cut Weight ( Kg )","Section","Raw Material Grade","Raw Material Type","Heat Treatment Process",
            "Raw Material Rate (Rs/Kg )","Heat Treatment Rate (Rs/Kg )","Flash Scrap Rate (Rs/Kg )",
            "Currency","Forging Unit","Job Complexity","Profit /WCI/ICC %",
            "Freight Charge (Rs/Kg )","CUSTOMER RFQ Qty / Annual","Customer Batch Qty ( Pcs )","Package?",
            "Shift Conversion ( Rs )","WHF Shift MOQ ( Pcs )","Package Rate (Rs/Kg )"
        ]:
            if k == "Package?":
                print(f"Package?: {'Yes' if (payload.get('pkg_toggle','yes')=='yes') else 'No'}")
            else:
                print(f"{k}: {results.get(k)}")
        print("\n--- Key Totals ---")
        for k in ["Total ( Rs/Pcs )","Unit Cost","Price per Piece ( Rs/Pcs )","RFQ Value per Year ( Rs )","Shift Adjustment Cost ( Rs/Pcs )","Package Cost per Piece ( Rs/Pcs )"]:
            print(f"{k}: {results.get(k)}")
        print(f"\nHistory path: {HISTORY_CSV}")
    logs = buf.getvalue()

    return results, logs, OUTPUT_ORDER

# -----------------------------------------------------------------------------
# History persistence (inputs first), ALWAYS append
# -----------------------------------------------------------------------------
def _expected_history_header():
    # keep a 'sig' column for compatibility, but we no longer de-dup by signature
    input_cols = [f"input::{k}" for k in INPUT_KEYS]
    return ["id", "timestamp", "sig"] + input_cols + OUTPUT_ORDER

def _ensure_history_header():
    _ensure_data_dir()
    expected = _expected_history_header()

    if not os.path.exists(HISTORY_CSV):
        with open(HISTORY_CSV, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(expected)
        return

    try:
        with open(HISTORY_CSV, "r", newline="", encoding="utf-8") as f:
            reader = csv.reader(f)
            header = next(reader, [])
    except Exception:
        header = []

    if header != expected:
        # keep old file (don't destroy history), start a fresh one
        backup = os.path.join(DATA_DIR, f"history_legacy_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
        try:
            shutil.move(HISTORY_CSV, backup)
        except Exception:
            pass
        with open(HISTORY_CSV, "w", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow(expected)

def append_history(payload: dict, results: dict, output_order: list):
    _ensure_history_header()
    fieldnames = _expected_history_header()

    row = {
        "id": str(uuid.uuid4()),
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "sig": str(uuid.uuid4()),  # write a random signature; no de-dup
    }

    for k in INPUT_KEYS:
        row[f"input::{k}"] = payload.get(k, "")

    for k in output_order:
        row[k] = results.get(k, "")

    try:
        with open(HISTORY_CSV, "a", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writerow(row)
    except Exception as e:
        # bubble the problem so page shows it
        raise RuntimeError(f"Failed writing history at {HISTORY_CSV}: {e}")

# -----------------------------------------------------------------------------
# Helpers: export DataFrame with your column list (drop inputs/hidden cols)
# -----------------------------------------------------------------------------
def _history_dataframe_export(ids=None):
    _ensure_history_header()
    if not os.path.exists(HISTORY_CSV):
        # empty frame with the expected export columns
        return pd.DataFrame(columns=EXPORT_COLUMNS)

    df = pd.read_csv(HISTORY_CSV)

    # Optionally filter by id
    if ids:
        df = df[df["id"].isin(ids)]

    # Ensure missing columns exist
    for c in EXPORT_COLUMNS:
        if c not in df.columns:
            df[c] = ""

    df = df[EXPORT_COLUMNS]
    return df

# -----------------------------------------------------------------------------
# Routes
# -----------------------------------------------------------------------------
@app.route("/", methods=["GET", "POST"])
def page_index():
    result = None
    ordered_keys = []
    lookup_messages = []

    rg, rt, hp = get_dropdown_options()

    if request.method == "POST":
        payload = {
            "customer_name": request.form.get("customer_name"),
            "part_number": request.form.get("part_number"),
            "drawing_number": request.form.get("drawing_number"),
            "part_description": request.form.get("part_description"),
            "category": request.form.get("category"),

            "net_wt": request.form.get("net_wt"),
            "section": request.form.get("section"),
            "currency": request.form.get("currency"),
            "forging_unit": request.form.get("forging_unit"),
            "job_complexity": request.form.get("job_complexity"),
            "rm_grade": request.form.get("rm_grade"),
            "rm_type": request.form.get("rm_type"),
            "ht_process": request.form.get("ht_process"),
            "profit_percent": request.form.get("profit_percent"),
            "freight_rate": request.form.get("freight_rate"),
            "rfq_qty_annual": request.form.get("rfq_qty_annual"),
            "customer_batch_qty": request.form.get("customer_batch_qty"),
            "pkg_toggle": request.form.get("pkg_toggle"),
        }
        try:
            result, _logs, ordered_keys = compute_from_inputs(payload)

            try:
                append_history(payload, result, ordered_keys)
                lookup_messages.append("Saved to data/history.csv. Use the History panel to manage entries.")
            except Exception as he:
                lookup_messages.append(f"History save error: {he}")

            mp = resolve_master_path()
            lookup_messages.append(f"Using master workbook: {mp}")
            lookup_messages.append(f"History path: {HISTORY_CSV}")
            if result.get("Raw Material Rate (Rs/Kg )") not in ("", None):
                lookup_messages.append(f"Raw Material Rate → {payload.get('rm_grade')} / {payload.get('rm_type')}: {result['Raw Material Rate (Rs/Kg )']}")
            if result.get("Heat Treatment Rate (Rs/Kg )") not in ("", None):
                lookup_messages.append(f"Heat Treatment Rate → {payload.get('rm_grade')} / {payload.get('ht_process')}: {result['Heat Treatment Rate (Rs/Kg )']}")
            if result.get("Flash Scrap Rate (Rs/Kg )") not in ("", None):
                lookup_messages.append(f"Flash/Scrap Rate: {result['Flash Scrap Rate (Rs/Kg )']}")
            if request.form.get("profit_percent"):
                lookup_messages.append(f"Profit /WCI/ICC % used (decimal): {result.get('Profit /WCI/ICC %')}")
            if result.get("Freight Charge (Rs/Kg )") not in ("", None):
                lookup_messages.append(f"Freight Rate: {result['Freight Charge (Rs/Kg )']}")
            if result.get("Cutting Rate (Rs/Kg )") not in ("", None):
                lookup_messages.append(f"Cutting Rate (per Kg): {result['Cutting Rate (Rs/Kg )']}")
            if result.get("Shift Adjustment Cost ( Rs/Pcs )") not in ("", None):
                lookup_messages.append(f"Shift Adjustment Cost: {result['Shift Adjustment Cost ( Rs/Pcs )']}")
            if result.get("Package Cost per Piece ( Rs/Pcs )") not in ("", None):
                lookup_messages.append(f"Package Cost/Piece (Rate × Unit Cost): {result['Package Cost per Piece ( Rs/Pcs )']}")
        except Exception as e:
            lookup_messages.append(f"Error: {e}")

    return render_template(
        "index.html",
        currencies=CURRENCIES,
        forging_units=FORGING_UNITS,
        job_complexities=JOB_COMPLEXITIES,
        rm_grades=rg,
        rm_types=rt,
        ht_processes=hp,
        result=result,
        ordered_keys=ordered_keys,
        lookup_messages=lookup_messages,
    )

@app.route("/api/calc", methods=["POST"])
def api_calc():
    try:
        payload = request.get_json(force=True) if request.is_json \
                  else {k: request.form.get(k) for k in request.form.keys()}
    except Exception:
        payload = {k: request.form.get(k) for k in request.form.keys()}

    if "net_wt" not in payload or payload["net_wt"] in (None, "", "null"):
        return jsonify({"ok": False, "error": "Missing required field: net_wt"}), 400

    results, logs, ordered_keys = compute_from_inputs(payload)

    try:
        append_history(payload, results, ordered_keys)
    except Exception as e:
        return jsonify({"ok": False, "error": f"{e}"}), 500

    return jsonify({"ok": True, "logs": logs, "results": results, "order": ordered_keys})

@app.route("/api/health", methods=["GET"])
def api_health():
    mp = resolve_master_path()
    rg, rt, hp = get_dropdown_options()
    return jsonify({
        "ok": True,
        "project_root": PROJECT_ROOT,
        "master_rates_path": mp or "",
        "master_rates_exists": bool(mp),
        "rm_grades": rg,
        "rm_types": rt,
        "ht_processes": hp,
        "currency_rates_inr_per": CURRENCY_INR_PER,
        "currency_symbols": CURRENCY_SYMBOL,
    })

# ---- Currency settings endpoints (for ⚙️ panel) ----
@app.route("/api/currency/get", methods=["GET"])
def api_currency_get():
    return jsonify({"ok": True, "rates_inr_per": CURRENCY_INR_PER, "symbols": CURRENCY_SYMBOL})

@app.route("/api/currency/set", methods=["POST"])
def api_currency_set():
    # IMPORTANT: declare global BEFORE any usage to avoid SyntaxError
    global CURRENCY_INR_PER
    data = request.get_json(force=True, silent=True) or {}
    rates = data.get("rates_inr_per") or {}
    updated = CURRENCY_INR_PER.copy()
    for k in DEFAULT_CURRENCY_INR_PER.keys():
        v = rates.get(k)
        try:
            fv = float(v)
            if fv > 0:
                updated[k] = fv
        except Exception:
            pass
    _save_currency_table(updated)
    CURRENCY_INR_PER = _load_currency_table()
    return jsonify({"ok": True, "rates_inr_per": CURRENCY_INR_PER})

# ---- History APIs for UI panel ----
@app.route("/api/history/list", methods=["GET"])
def api_history_list():
    _ensure_history_header()
    if not os.path.exists(HISTORY_CSV):
        return jsonify({"ok": True, "rows": []})

    df = pd.read_csv(HISTORY_CSV)
    cols = ["id", "timestamp", "Customer name", "Part Number", "Category", "Unit Cost", "Currency"]
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df = df[cols].sort_values("timestamp", ascending=False)

    return jsonify({"ok": True, "rows": df.to_dict(orient="records")})

@app.route("/api/history/get", methods=["GET"])
def api_history_get():
    _ensure_history_header()
    rid = request.args.get("id", "")
    if not os.path.exists(HISTORY_CSV) or not rid:
        return jsonify({"ok": False, "error": "Not found"}), 404
    df = pd.read_csv(HISTORY_CSV)
    hit = df[df["id"] == rid]
    if hit.empty:
        return jsonify({"ok": False, "error": "Not found"}), 404

    row = hit.iloc[0]
    inputs = {}
    for k in INPUT_KEYS:
        col = f"input::{k}"
        inputs[k] = row[col] if col in hit.columns else ""
    return jsonify({"ok": True, "inputs": inputs})

@app.route("/api/history/delete", methods=["POST"])
def api_history_delete():
    data = request.get_json(force=True, silent=True) or {}
    ids = data.get("ids") or []
    if not ids:
        return jsonify({"ok": False, "error": "No ids provided"}), 400

    if not os.path.exists(HISTORY_CSV):
        return jsonify({"ok": True, "deleted": 0})

    df = pd.read_csv(HISTORY_CSV)
    before = len(df)
    df = df[~df["id"].isin(ids)]
    df.to_csv(HISTORY_CSV, index=False)
    return jsonify({"ok": True, "deleted": before - len(df)})

# ---- Filtered export (Excel / CSV) with optional ?ids=... ----
@app.route("/history/xlsx", methods=["GET"])
def history_xlsx():
    ids = request.args.get("ids")
    ids = [x for x in ids.split(",")] if ids else None

    df = _history_dataframe_export(ids)
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    tmp.close()

    try:
        with pd.ExcelWriter(tmp.name, engine="xlsxwriter") as writer:
            df.to_excel(writer, sheet_name="History", index=False)
            ws = writer.sheets["History"]
            ws.freeze_panes(1, 1)
            for idx, col in enumerate(df.columns, 1):
                width = max(12, min(50, int(df[col].astype(str).str.len().quantile(0.90)) + 4))
                ws.set_column(idx-1, idx-1, width)
    except Exception:
        with pd.ExcelWriter(tmp.name) as writer:
            df.to_excel(writer, sheet_name="History", index=False)

    return send_file(tmp.name, as_attachment=True, download_name="estimation_history.xlsx")

@app.route("/history/csv", methods=["GET"])
def history_csv():
    ids = request.args.get("ids")
    ids = [x for x in ids.split(",")] if ids else None
    df = _history_dataframe_export(ids)

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".csv", mode="w", encoding="utf-8", newline="")
    df.to_csv(tmp, index=False)
    tmp.close()
    return send_file(tmp.name, as_attachment=True, download_name="estimation_history.csv")

# Back-compat raw dump (JSON)
@app.route("/api/history", methods=["GET"])
def api_history():
    _ensure_history_header()
    if not os.path.exists(HISTORY_CSV):
        return jsonify({"ok": True, "columns": _expected_history_header(), "rows": [], "count": 0})
    try:
        df = pd.read_csv(HISTORY_CSV)
        return jsonify({
            "ok": True,
            "columns": list(df.columns),
            "rows": df.to_dict(orient="records"),
            "count": len(df),
        })
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

@app.route("/api/download/<token>", methods=["GET"])
def api_download(token):
    path = os.path.join(tempfile.gettempdir(), token)
    if os.path.exists(path):
        return send_file(path, as_attachment=True, download_name=token)
    return jsonify({"ok": False, "error": "File not found"}), 404

# -----------------------------------------------------------------------------
if __name__ == "__main__":
    print("PROJECT_ROOT:", PROJECT_ROOT)
    print("BASE_DIR:", BASE_DIR)
    print("master workbook:", resolve_master_path() or "NOT FOUND")
    _ensure_history_header()
    app.run(host="0.0.0.0", port=5001, debug=True)
