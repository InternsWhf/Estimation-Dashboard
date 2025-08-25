import pandas as pd
import numpy as np
from typing import Optional, Dict, Any

# Import your shared formula helpers (kept same function names)
from more_complex import (
    calc_yield, calc_input_wt, calc_rm_cost, calc_flash_cost, calc_net_rm_cost,
    calc_cutting, calc_forging_conv_cost, calc_whf_shift_moq, calc_shift_tons,
    calc_ht_cost, calc_mpisbgr_cost, calc_total_cost, calc_profit, calc_forge_shop_total,
    calc_wci_icc, calc_rejection_rm_conv, calc_sacrificial_forging_cost, calc_pieces_per_lot,
    calc_testing, calc_freight_charges, calc_packaging, calc_cost_per_piece, calc_unit_cost,
    calc_price_by_currency, calc_price_per_kg_supply_wt, calc_process_price_per_kg_output,
    calc_rfq_value_per_year, calc_rm_per_year, calc_conv_per_year, calc_scrap_per_year,
    calc_profit_per_year, calc_total_income_per_piece, calc_no_of_shift_per_year,
    calc_annual_tons, calc_batch_qty, calc_actual_conversion_basic, calc_actual_conversion_per_piece,
    calc_actual_conversion_per_cut_wt, calc_actual_conversion_per_shift, calc_no_of_shift_per_month
)

class ComprehensiveEstimator:
    """
    Reads your master workbook and computes the full result set using your final formulas:
      - Profit as decimal (0.10 == 10%)
      - Input Wt = Cut Wt * 1.05
      - Cutting = ((Section^2) / 625.16) * CuttingRate
      - CuttingRate is pulled from a column named "Cutting rate RS/Kg" anywhere in the workbook,
        otherwise falls back to the 'CUTTING COST' sheet (Inhouse rows heuristic).
    """

    def __init__(self, excel_file_path: str):
        self.excel_file = excel_file_path
        self.xl = pd.ExcelFile(self.excel_file)
        self.sheets: Dict[str, pd.DataFrame] = {}
        self._load_all()

    # --------------------- Loaders ---------------------

    def _load_all(self):
        for name in self.xl.sheet_names:
            try:
                self.sheets[name] = pd.read_excel(self.xl, sheet_name=name)
            except Exception:
                self.sheets[name] = pd.read_excel(self.xl, sheet_name=name, header=None)

    def _get_sheet_like(self, *candidates):
        # return the first sheet whose name contains any candidate (case-insensitive)
        names = {n.lower(): n for n in self.sheets.keys()}
        for cand in candidates:
            key = cand.lower()
            for low, orig in names.items():
                if key in low:
                    return self.sheets[orig]
        return None

    # --------------------- Robust picks ---------------------

    def _first_numeric_under_header(self, df: pd.DataFrame, header_names):
        """
        Find a header column matching any header_names (case/space/slash-insensitive),
        return the first numeric value in that column.
        """
        if df is None or df.empty:
            return None
        norm = lambda s: str(s).strip().lower().replace(" ", "").replace("/", "")
        target = [norm(h) for h in header_names]
        # normalize columns
        colmap = {c: norm(c) for c in df.columns}
        inv = {v: k for k, v in colmap.items()}
        for t in target:
            if t in inv:
                col = inv[t]
                ser = pd.to_numeric(df[col], errors="coerce").dropna()
                if not ser.empty:
                    return float(ser.iloc[0])
        return None

    def get_cutting_rate_rskg(self) -> Optional[float]:
        """
        Try to read a column named 'Cutting rate RS/Kg' anywhere in the workbook.
        If not found, fall back to sheet 'CUTTING COST' with a simple heuristic.
        """
        header_variants = ["Cutting rate RS/Kg", "Cutting rate (RS/Kg)", "CuttingrateRS/Kg"]
        # 1) scan all sheets for such a column
        for name, df in self.sheets.items():
            rate = self._first_numeric_under_header(df, header_variants)
            if rate is not None:
                return rate

        # 2) fallback: use 'CUTTING COST' sheet if present
        cdf = self._get_sheet_like("CUTTING COST")
        if cdf is not None and not cdf.empty:
            # try a typical layout: choose any numeric cell under a column that looks like 'Inhouse'
            # or a column labelled 'Rs/kg'
            for guess in ["Inhouse", "Rs/kg", "Rate", "Cutting"]:
                rate = self._first_numeric_under_header(cdf, [guess])
                if rate is not None:
                    return rate

        return None

    def get_rm_rate(self, rm_grade: str, rm_type: str) -> Optional[float]:
        rm_df = self._get_sheet_like("RM COST", "RM RATE")
        if rm_df is None or rm_df.empty:
            return None
        # expect columns like 'RM Grade','RM Type', and a numeric rate column (Rs/kg or latest date)
        # try common names in order
        num_cols = [c for c in rm_df.columns if pd.api.types.is_numeric_dtype(rm_df[c])]
        rate_col = None
        # prefer an explicit 'RM Rate' or 'Rs/kg' column if present
        for cand in ["RM Rate", "Rs/kg", "Rate", "RM Rate (Rs/kg)"]:
            if cand in rm_df.columns:
                rate_col = cand
                break
        if rate_col is None:
            rate_col = num_cols[0] if num_cols else None
        if rate_col is None:
            return None

        mask = (rm_df["RM Grade"].astype(str) == str(rm_grade)) & (rm_df["RM Type"].astype(str) == str(rm_type))
        hit = rm_df.loc[mask]
        if hit.empty:
            return None
        return float(hit.iloc[0][rate_col])

    def get_ht_rate(self, ht_process: str, rm_grade: Optional[str] = None) -> Optional[float]:
        hdf = self._get_sheet_like("HT COST", "HT RATE", "HT RATES")
        if hdf is None or hdf.empty:
            return None
        # accept either 'HT Process' or 'HT'
        proc_col = "HT Process" if "HT Process" in hdf.columns else ("HT" if "HT" in hdf.columns else None)
        if proc_col is None:
            return None
        # prefer a 'Rs/kg' numeric column
        rate_col = "Rs/kg" if "Rs/kg" in hdf.columns else None
        if rate_col is None:
            # otherwise pick first numeric col
            num_cols = [c for c in hdf.columns if pd.api.types.is_numeric_dtype(hdf[c])]
            rate_col = num_cols[0] if num_cols else None
        if rate_col is None:
            return None
        # match by process (and rm_grade if provided & sheet has such a column)
        mask = (hdf[proc_col].astype(str) == str(ht_process))
        if rm_grade and "Heat Treatment" in hdf.columns:
            mask = mask & (hdf["Heat Treatment"].astype(str) == str(rm_grade))
        hit = hdf.loc[mask]
        if hit.empty:
            return None
        return float(hit.iloc[0][rate_col])

    def get_fu_params(self, forging_unit: str) -> Dict[str, Any]:
        """
        Returns selected FU parameters from an 'Input Data 2' type sheet if available.
        Keys we try to read (optional): Cycle Time, Forging Conversion Cost, MPI/SB/GR Rate,
        WCI/ICC rate, Rejection, Sacrificial Forging Rate, Testing Charges per HT lot,
        Pkg, NDT rate.
        """
        fu_df = None
        # find a sheet that looks like "Input Data 2"
        for nm in self.sheets.keys():
            if "input" in nm.lower() and "2" in nm.lower():
                fu_df = self.sheets[nm]
                break
        if fu_df is None or fu_df.empty or "Forging Unit" not in fu_df.columns:
            return {}

        row = fu_df.loc[fu_df["Forging Unit"].astype(str) == str(forging_unit)]
        if row.empty:
            return {}

        row = row.iloc[0]
        pick = lambda k: float(row[k]) if (k in fu_df.columns and pd.notna(row[k])) else None
        return {
            "Cycle Time": pick("Cycle Time"),
            "Forging Conversion Cost": pick("Forging Conversion Cost"),
            "MPI/SB/GR Rate": pick("MPI/SB/GR Rate"),
            "WCI/ICC rate": pick("WCI/ICC rate"),
            "Rejection": pick("Rejection"),
            "Sacrificial Forging Rate": pick("Sacrificial Forging Rate"),
            "Testing Charges per HT lot": pick("Testing Charges per HT lot"),
            "Pkg": pick("Pkg"),
            "NDT rate": pick("NDT rate"),
        }

    # --------------------- Master compute ---------------------

    def calculate_all(
        self,
        *,
        net_wt: float,
        cut_wt: float,
        section: float,
        rm_grade: str,
        rm_type: str,
        ht_process: str,
        forging_unit: str,
        profit_percent_decimal: float = 0.10,   # 10%
        rfq_qty_annual: Optional[float] = None,
        customer_batch_qty: Optional[float] = None,
        manual_freight_rate_rskg: Optional[float] = None,
        currency_code: str = "INR"
    ) -> Dict[str, Any]:

        # 1) Deriveds
        input_wt = calc_input_wt(cut_wt)                           # Cut * 1.05
        rm_rate = self.get_rm_rate(rm_grade, rm_type)              # Rs/kg
        ht_rate = self.get_ht_rate(ht_process, rm_grade)           # Rs/kg
        cutting_rate = self.get_cutting_rate_rskg()                # Rs/kg (from 'Cutting rate RS/Kg')
        fu = self.get_fu_params(forging_unit) or {}

        # Guard defaults (decimal rates)
        wci_icc_rate = (fu.get("WCI/ICC rate") or 0.0)
        rejection_rate = (fu.get("Rejection") or 0.0)
        sacrificial_rate = (fu.get("Sacrificial Forging Rate") or 0.0)
        conv_rate = (fu.get("Forging Conversion Cost") or 0.0)
        mpisbgr_rate = (fu.get("MPI/SB/GR Rate") or 0.0)
        pkg_rate = (fu.get("Pkg") or 0.0)
        ndt_rate_rskg = (fu.get("NDT rate") or 0.0)               # treat as Rs/kg for NDT; convert to Rs/pc below
        testing_per_lot = (fu.get("Testing Charges per HT lot") or 0.0)
        cycle_time = fu.get("Cycle Time")

        # 2) Core calcs
        yld = calc_yield(net_wt, cut_wt)
        rm_cost = calc_rm_cost(input_wt, rm_rate) if (rm_rate is not None) else None
        # Flash scrap rate: use 30 by default if not present anywhere
        flash_scrap_rate_rskg = 30.0
        flash = calc_flash_cost(input_wt, net_wt, flash_scrap_rate_rskg)
        net_rm_cost = calc_net_rm_cost(rm_cost, flash) if (rm_cost is not None) else None

        # Cutting outputs
        cutting_rskg = cutting_rate or 0.0
        cutting_rspc = calc_cutting(section, cutting_rskg) if cutting_rate is not None else 0.0

        forging_conv_cost = calc_forging_conv_cost(cut_wt, conv_rate)
        whf_shift_moq = calc_whf_shift_moq(cycle_time) if cycle_time else None
        shift_tons = calc_shift_tons(whf_shift_moq, cut_wt) if whf_shift_moq else None

        ht_cost = calc_ht_cost(net_wt, ht_rate) if ht_rate is not None else 0.0
        mpisbgr_cost = calc_mpisbgr_cost(net_wt, mpisbgr_rate) if mpisbgr_rate else 0.0

        total_cost = calc_total_cost(
            net_rm_cost or 0.0, cutting_rspc, forging_conv_cost, ht_cost, mpisbgr_cost
        )

        profit = calc_profit(total_cost, profit_percent_decimal)
        forge_shop_total = calc_forge_shop_total(total_cost, profit)

        wci_icc = calc_wci_icc(forge_shop_total, wci_icc_rate) if wci_icc_rate else 0.0
        rej_rm_conv = calc_rejection_rm_conv(forge_shop_total, rejection_rate) if rejection_rate else 0.0
        sacrificial_cost = calc_sacrificial_forging_cost(total_cost, sacrificial_rate) if sacrificial_rate else 0.0

        pieces_per_lot = calc_pieces_per_lot(net_wt)
        testing = calc_testing(testing_per_lot, pieces_per_lot, customer_batch_qty or pieces_per_lot)

        # NDT cost: treat ndt_rate as Rs/kg -> Rs/pc = ndt_rate * net_wt
        ndt_cost = (ndt_rate_rskg * net_wt) if ndt_rate_rskg else 0.0

        packaging = calc_packaging(net_wt, pkg_rate) if pkg_rate else 0.0

        # Freight
        freight_rate_rskg = manual_freight_rate_rskg if manual_freight_rate_rskg is not None else 0.0
        freight_rspc = calc_freight_charges(freight_rate_rskg, net_wt) if freight_rate_rskg else 0.0

        cost_per_piece = calc_cost_per_piece(
            forge_shop_total, 0.0, wci_icc, rej_rm_conv, sacrificial_cost, testing, packaging, ndt_cost
        )
        unit_cost = calc_unit_cost(cost_per_piece, freight_rspc)
        price_by_currency = calc_price_by_currency(unit_cost, 1.0)  # passthrough
        price_per_piece = price_by_currency
        price_per_kg_supply_wt = calc_price_per_kg_supply_wt(price_by_currency, net_wt)

        # Annuals (if RFQ qty provided)
        annuals = {}
        if rfq_qty_annual:
            annuals = {
                "Annual Tons": calc_annual_tons(rfq_qty_annual, input_wt),
                "RFQ Value per Year": calc_rfq_value_per_year(unit_cost, rfq_qty_annual),
                "RM per Year": calc_rm_per_year(net_rm_cost or 0.0, rfq_qty_annual),
                "Conv per Year": calc_conv_per_year(forging_conv_cost, rfq_qty_annual),
                "Scrap per Year": calc_scrap_per_year(flash, rfq_qty_annual),
                "Profit per Year": calc_profit_per_year(profit, rfq_qty_annual),
                "No of shift per year": calc_no_of_shift_per_year(rfq_qty_annual, whf_shift_moq or 1) if whf_shift_moq else "",
            }

        # Batch / conversion analytics (if batch provided)
        analytics = {}
        if customer_batch_qty:
            analytics = {
                "Batch Qty": calc_batch_qty(customer_batch_qty, input_wt),
                "Actual Conversion Basic": calc_actual_conversion_basic(forging_conv_cost, profit),
                "Actual Conversion Per Piece": calc_actual_conversion_per_piece(
                    forge_shop_total, net_rm_cost or 0.0, cutting_rspc, ht_cost, mpisbgr_cost, ndt_cost
                ),
            }
            analytics["Actual Conversion Per Cut Wt"] = calc_actual_conversion_per_cut_wt(
                analytics["Actual Conversion Per Piece"], cut_wt
            )
            if whf_shift_moq:
                analytics["Actual Conversion Per Shift"] = calc_actual_conversion_per_shift(customer_batch_qty, whf_shift_moq)
                if "No of shift per year" in annuals and annuals["No of shift per year"]:
                    analytics["No of Shift Per Month"] = calc_no_of_shift_per_month(annuals["No of shift per year"])

        # ----- Build ordered result map per your sequence -----
        out = {
            "CUSTOMER RFQ Qty / Annual": rfq_qty_annual or "",
            "Annual Tons": annuals.get("Annual Tons", ""),
            "Customer batch qty": customer_batch_qty or "",
            "Batch qty. Wt.": analytics.get("Batch Qty", ""),
            "WHF Shift MOQ": whf_shift_moq or "",
            "Job Complexity": "",  # not derived here (comes from Input Data 1 in your app)
            "Net Weight": net_wt,
            "Yield": yld,
            "Cut Weight Kg": cut_wt,
            "Input Weight Kg": input_wt,
            "Section": section,
            "RM Grade": rm_grade,
            "RM Type": rm_type,
            "RM Rate Rs/Kg": rm_rate or "",
            "RM Cost": rm_cost or "",
            "Flash Scrap Rt. Rs/Kg": flash_scrap_rate_rskg,
            "Flash Rs/Pcs": flash,
            "Net RM Cost": net_rm_cost or "",
            "Cutting Rs/Kg": cutting_rskg if cutting_rate is not None else "",
            "Cutting Rs/Pcs": cutting_rspc if cutting_rate is not None else "",
            "Forging Unit": forging_unit,
            "Forging Conversion Rs/Kg": conv_rate or "",
            "Forging Conversion Cost": forging_conv_cost,
            "Cycle time, secs": cycle_time or "",
            "Shift Tons": shift_tons or "",
            "HT Process": ht_process,
            "HT Rate (Rs/kg)": ht_rate or "",
            "HT Cost": ht_cost,
            "MPI/SB/GR Rate Rs/Kg": mpisbgr_rate or "",
            "MPI/SB/GR Rs/Pcs": mpisbgr_cost or "",
            "Other testing NDT rate": ndt_rate_rskg or "",
            "Total": total_cost,
            "Profit (on Total) %": profit_percent_decimal * 100.0,  # show as 10.0 for 0.10
            "Profit (on Total)": profit,
            "Forge shop Total": forge_shop_total,
            "Die Factor": 0.0,  # not computed here (needs your die data); app can inject later
            "WCI / ICC": wci_icc,
            "Rejection On RM & Conversion": rej_rm_conv,
            "Sacrificial Forging Rate": sacrificial_rate or "",
            "Testing Charges per HT lot": testing_per_lot or "",
            "No of pieces in one lots": pieces_per_lot,
            "Pkg Rs/Kg": pkg_rate or "",
            "Pkg Cost/Piece": packaging or "",
            "Freight Charge Rs/Kg": freight_rate_rskg or "",
            "Freight Charge Rs/Pcs": freight_rspc or "",
            "Unit Cost": unit_cost,
            "Currency": currency_code,
            "Price per Piece": price_per_piece,
        }

        # include some of the annuals you show in tables elsewhere
        out.update({
            "RFQ Value per Year": annuals.get("RFQ Value per Year", ""),
            "RM per Year": annuals.get("RM per Year", ""),
            "Conv per Year": annuals.get("Conv per Year", ""),
            "Scrap per Year": annuals.get("Scrap per Year", ""),
            "Profit per Year": annuals.get("Profit per Year", ""),
            "No of shift per year": annuals.get("No of shift per year", ""),
        })
        out.update({
            "Actual Conversion Basic": analytics.get("Actual Conversion Basic", ""),
            "Actual Conversion Per Piece": analytics.get("Actual Conversion Per Piece", ""),
            "Actual Conversion Per Cut Wt": analytics.get("Actual Conversion Per Cut Wt", ""),
            "Actual Conversion Per Shift": analytics.get("Actual Conversion Per Shift", ""),
            "No of Shift Per Month": analytics.get("No of Shift Per Month", ""),
        })

        return out
