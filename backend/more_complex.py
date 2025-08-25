import pandas as pd

# =========================
# Workbook Loaders
# =========================

def load_rm_cost_data(filepath):
    """Load RM cost data from Excel file (sheet: RM COST)."""
    df = pd.read_excel(filepath, sheet_name='RM COST')
    # Normalize to a stable schema if needed
    if len(df.columns) >= 5:
        df = df.rename(columns={
            df.columns[0]: 'RM Grade',
            df.columns[1]: 'HT',
            df.columns[2]: 'RM Type',
            df.columns[3]: 'Description',
            df.columns[4]: 'RM Rate'
        })
    return df


def load_ht_rates_data(filepath):
    """Load HT rates data from Excel file (sheet: HT RATES)."""
    df = pd.read_excel(filepath, sheet_name='HT RATES')
    return df


def _norm_col(s: str) -> str:
    return str(s).strip().lower().replace(" ", "").replace("/", "")


def _first_numeric_under_header(df: pd.DataFrame, header_names):
    """
    Find a column whose header matches any of header_names (case/space/slash-insensitive),
    return the first numeric value in that column.
    """
    if df is None or df.empty:
        return None
    targets = [_norm_col(h) for h in header_names]
    colmap = {c: _norm_col(c) for c in df.columns}
    inv = {v: k for k, v in colmap.items()}
    for t in targets:
        if t in inv:
            col = inv[t]
            ser = pd.to_numeric(df[col], errors="coerce").dropna()
            if not ser.empty:
                return float(ser.iloc[0])
    return None


def _get_sheet_like(xl: pd.ExcelFile, *candidates):
    for name in xl.sheet_names:
        low = name.lower()
        if any(c.lower() in low for c in candidates):
            try:
                return pd.read_excel(xl, sheet_name=name)
            except Exception:
                return pd.read_excel(xl, sheet_name=name, header=None)
    return None


def load_cutting_rate(filepath):
    """
    Find 'Cutting rate RS/Kg' (or common variants) anywhere in the workbook.
    Returns a float or None.
    """
    xl = pd.ExcelFile(filepath)
    header_variants = [
        "Cutting rate RS/Kg", "Cutting rate (RS/Kg)", "Cutting Rate Rs/Kg",
        "CuttingrateRS/Kg", "Cutting Rate", "Cutting Rs/Kg", "Cutting rs/kg"
    ]
    for sheet_name in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet_name)
        rate = _first_numeric_under_header(df, header_variants)
        if rate is not None:
            return rate

    # Fallback: a sheet that looks like CUTTING COST
    cdf = _get_sheet_like(xl, "CUTTING COST", "CUTTING")
    if cdf is not None:
        for guess in ["Cutting rate RS/Kg", "Rs/kg", "Rate", "Cutting"]:
            rate = _first_numeric_under_header(cdf, [guess])
            if rate is not None:
                return rate
    return None


# =========================
# Interactive Selectors (RM/HT)
# =========================

def _first_numeric_in_series(s: pd.Series):
    for v in s.values:
        try:
            fv = float(v)
            if pd.notna(fv):
                return fv
        except Exception:
            continue
    return None


def get_rm_rate_interactive(rm_cost_data, rm_grade):
    """Interactive RM Rate selection with user verification and edit options."""
    # Handle both numeric and alphanumeric RM Grades
    try:
        rm_grade_int = int(rm_grade)
        filtered = rm_cost_data[rm_cost_data['RM Grade'] == rm_grade_int]
    except ValueError:
        filtered = rm_cost_data[rm_cost_data['RM Grade'] == rm_grade]

    if filtered.empty:
        print(f"\nRM Grade '{rm_grade}' not found in RM COST sheet.")
        print("Available RM Grades:")
        available_grades = rm_cost_data['RM Grade'].dropna().unique()
        for grade in available_grades:
            print(f"  - {grade}")

        manual_option = input("\nWould you like to enter RM Rate manually? (y/n): ").lower()
        if manual_option == 'y':
            while True:
                try:
                    manual_rate = float(input("Enter RM Rate (Rs/kg): "))
                    return manual_rate, None
                except ValueError:
                    print("Invalid rate. Please enter a numeric value.")
        else:
            raise ValueError(f"RM Grade '{rm_grade}' not found and manual input declined.")

    print(f"\n=== RM RATE OPTIONS FOR GRADE '{rm_grade}' ===")
    print("-" * 50)

    options = []
    for idx, row in filtered.iterrows():
        rate = row.get('RM Rate')
        if pd.isna(rate):
            rate = _first_numeric_in_series(row)
        options.append({
            'index': idx,
            'ht': row.get('HT', ''),
            'rm_type': row.get('RM Type', ''),
            'rate': rate
        })
        print(f"{len(options)}. HT: {options[-1]['ht']}, RM Type: {options[-1]['rm_type']}, Rate: Rs. {options[-1]['rate']}/kg")

    # Prefer CC Rolled if present
    recommended = None
    for i, option in enumerate(options):
        rmt = option['rm_type']
        if isinstance(rmt, str) and 'cc rolled' in rmt.lower():
            recommended = i + 1
            break
    if recommended:
        print(f"\nRecommended: Option {recommended} (CC Rolled)")

    while True:
        try:
            choice = input(f"\nSelect option (1-{len(options)}) or press Enter for recommended/first: ").strip()
            if choice == "":
                if recommended:
                    selected = options[recommended - 1]
                else:
                    selected = options[0]
            else:
                num = int(choice)
                if 1 <= num <= len(options):
                    selected = options[num - 1]
                else:
                    print(f"Please enter a number between 1 and {len(options)}")
                    continue

            print(f"\nSelected: HT: {selected['ht']}, RM Type: {selected['rm_type']}, Rate: Rs. {selected['rate']}/kg")
            confirm = input("Is this correct? (y/n): ").lower()
            if confirm == 'y':
                return selected['rate'], selected['ht']
            elif confirm == 'n':
                while True:
                    try:
                        new_rate = float(input("Enter new RM Rate (Rs/kg): "))
                        print(f"Updated RM Rate: Rs. {new_rate}/kg")
                        return new_rate, selected['ht']
                    except ValueError:
                        print("Invalid rate. Please enter a numeric value.")
            else:
                print("Please enter 'y' or 'n'.")
        except ValueError:
            print("Please enter a valid number.")


def get_rm_rate(rm_cost_data, rm_grade, ht=None, rm_type=None):
    """Get RM Rate based on RM Grade, HT, and RM Type (non-interactive)."""
    try:
        rm_grade_int = int(rm_grade)
        filtered = rm_cost_data[rm_cost_data['RM Grade'] == rm_grade_int]
    except ValueError:
        filtered = rm_cost_data[rm_cost_data['RM Grade'] == rm_grade]

    if ht:
        filtered = filtered[filtered['HT'] == ht]
    if rm_type:
        filtered = filtered[filtered['RM Type'] == rm_type]

    if filtered.empty:
        raise ValueError(f"No RM Rate found for RM Grade: {rm_grade}, HT: {ht}, RM Type: {rm_type}")

    if len(filtered) > 1:
        print(f"\nMultiple options found for RM Grade {rm_grade}:")
        for _, row in filtered.iterrows():
            print(f"  - HT: {row.get('HT')}, RM Type: {row.get('RM Type')}, Rate: Rs. {row.get('RM Rate')}/kg")
        print(f"Using first option: HT: {filtered.iloc[0].get('HT')}, RM Type: {filtered.iloc[0].get('RM Type')}")

    return filtered.iloc[0]['RM Rate']


# =========================
# Basic Input Helpers
# =========================

def get_user_inputs():
    """Get weight inputs from user (Input Wt is always Cut * 1.05)."""
    print("\n=== ENTER WEIGHT VALUES ===")
    print("-" * 30)

    try:
        print("Which weight would you like to input?")
        print("1. Net Weight (kg)")
        print("2. Cut Weight (kg)")

        choice = input("Enter your choice (1 or 2): ").strip()

        if choice == "1":
            net_wt = float(input("Enter Net Wt (kg): "))
            cut_wt = round(net_wt * 1.30, 2)
            print(f"Cut Wt calculated: {cut_wt:.2f} kg (Net Wt × 1.30)")
            confirm = input("Is this Cut Weight correct? (y/n): ").lower()
            if confirm == 'n':
                cut_wt = float(input("Enter new Cut Weight (kg): "))

        elif choice == "2":
            cut_wt = float(input("Enter Cut Wt (kg): "))
            net_wt = round(cut_wt / 1.30, 2)
            print(f"Net Wt calculated: {net_wt:.2f} kg (Cut Wt / 1.30)")
            confirm = input("Is this Net Weight correct? (y/n): ").lower()
            if confirm == 'n':
                net_wt = float(input("Enter new Net Weight (kg): "))
        else:
            print("Invalid choice. Please enter 1 or 2.")
            return get_user_inputs()

        input_wt = round(cut_wt * 1.05, 2)
        print(f"Input Wt calculated: {input_wt:.2f} kg (Cut Wt × 1.05)")
        return net_wt, cut_wt, input_wt
    except ValueError:
        print("Invalid input. Please enter numeric values.")
        return get_user_inputs()


def get_rm_grade_input(rm_cost_data):
    """Get RM Grade input from user."""
    print("\n=== ENTER RM GRADE ===")
    print("-" * 20)

    available_grades = rm_cost_data['RM Grade'].dropna().unique()
    print("Available RM Grades:")
    for grade in available_grades:
        print(f"  - {grade}")
    print()

    rm_grade = input("Enter RM Grade: ")
    return rm_grade


def get_section_input():
    """Get section input from user."""
    print("\n=== ENTER SECTION ===")
    print("-" * 20)

    try:
        section = float(input("Enter Section (mm): "))
        return section
    except ValueError:
        print("Invalid input. Please enter a numeric value.")
        return get_section_input()


def get_ht_rate_interactive(ht_rates_data, rm_grade, ht_process=None):
    """Interactive HT Rate selection with user verification and edit options."""
    if ht_process:
        try:
            rm_grade_int = int(rm_grade)
            filtered = ht_rates_data[(ht_rates_data['Heat Treatment'] == rm_grade_int) &
                                     (ht_rates_data['HT Process'] == ht_process)]
        except ValueError:
            filtered = ht_rates_data[(ht_rates_data['Heat Treatment'] == rm_grade) &
                                     (ht_rates_data['HT Process'] == ht_process)]

        if not filtered.empty:
            ht_rate = filtered.iloc[0]['Rs/kg']
            print(f"\nHT Rate automatically selected: {ht_process} process at Rs. {ht_rate}/kg")
            edit_option = input("Press Enter to continue or 'e' to edit: ").lower()
            if edit_option == 'e':
                while True:
                    try:
                        new_rate = float(input("Enter new HT Rate (Rs/kg): "))
                        print(f"Updated HT Rate: Rs. {new_rate}/kg")
                        return new_rate
                    except ValueError:
                        print("Invalid rate. Please enter a numeric value.")
            return ht_rate

    try:
        rm_grade_int = int(rm_grade)
        filtered = ht_rates_data[ht_rates_data['Heat Treatment'] == rm_grade_int]
    except ValueError:
        filtered = ht_rates_data[ht_rates_data['Heat Treatment'] == rm_grade]

    if filtered.empty:
        print(f"\nRM Grade '{rm_grade}' not found in HT RATES sheet.")
        print("Available Heat Treatment Grades:")
        available_grades = ht_rates_data['Heat Treatment'].dropna().unique()
        for grade in available_grades:
            print(f"  - {grade}")

        manual_option = input("\nWould you like to enter HT Rate manually? (y/n): ").lower()
        if manual_option == 'y':
            while True:
                try:
                    manual_rate = float(input("Enter HT Rate (Rs/kg): "))
                    return manual_rate
                except ValueError:
                    print("Invalid rate. Please enter a numeric value.")
        else:
            raise ValueError(f"RM Grade '{rm_grade}' not found in HT RATES and manual input declined.")

    print(f"\n=== HT RATE OPTIONS FOR GRADE '{rm_grade}' ===")
    print("-" * 50)

    options = []
    for _, row in filtered.iterrows():
        options.append({
            'ht_process': row['HT Process'],
            'rate': row['Rs/kg']
        })
        print(f"{len(options)}. HT Process: {row['HT Process']}, Rate: Rs. {row['Rs/kg']}/kg")

    while True:
        try:
            choice = input(f"\nSelect option (1-{len(options)}) or press Enter for first option: ").strip()
            if choice == "":
                selected = options[0]
            else:
                num = int(choice)
                if 1 <= num <= len(options):
                    selected = options[num - 1]
                else:
                    print(f"Please enter a number between 1 and {len(options)}")
                    continue

            print(f"\nSelected: HT Process: {selected['ht_process']}, Rate: Rs. {selected['rate']}/kg")

            confirm = input("Is this correct? (y/n): ").lower()
            if confirm == 'y':
                return selected['rate']
            elif confirm == 'n':
                while True:
                    try:
                        new_rate = float(input("Enter new HT Rate (Rs/kg): "))
                        print(f"Updated HT Rate: Rs. {new_rate}/kg")
                        return new_rate
                    except ValueError:
                        print("Invalid rate. Please enter a numeric value.")
            else:
                print("Please enter 'y' for yes or 'n' for no.")
        except ValueError:
            print("Please enter a valid number.")


def load_inputs(filepath):
    """Load input data from Excel file (sheet: DRAWING INPUT)."""
    df = pd.read_excel(filepath, sheet_name='DRAWING INPUT')
    return df.iloc[0]  # assuming values are in first row


# =========================
# Formulas
# =========================

def calc_yield(net_wt, cut_wt):
    return round(net_wt / cut_wt, 3)

def calc_input_wt(cut_wt):
    # Final rule: Input wt = Cut wt × 1.05
    return round(cut_wt * 1.05, 2)

def calc_rm_cost(input_wt, rm_rate):
    return round(input_wt * rm_rate, 2)

def calc_flash_cost(input_wt, net_wt, flash_scrap_rate):
    return round((input_wt - net_wt) * 0.8 * flash_scrap_rate, 2)

def calc_net_rm_cost(rm_cost, flash_cost):
    return round(rm_cost - flash_cost, 2)

def calc_cutting(section, cutting_cost_rate):
    # Final rule: ((Section^2) / 625.16) * CuttingRate
    return round((section * section) / 625.16 * cutting_cost_rate, 2)

def calc_forging_conv_cost(cut_wt, conv_rate):
    return round(cut_wt * conv_rate, 2)

def calc_shift_tons(whf_shift_moq, cut_wt):
    return round((whf_shift_moq * cut_wt) / 1000, 2)

def calc_ht_cost(net_wt, ht_rate):
    return round(net_wt * ht_rate, 2)

def calc_mpisbgr_cost(net_wt, mpisbgr_rate):
    return round(net_wt * mpisbgr_rate, 1)

def calc_total_cost(net_rm_cost, cutting, forging_conv_cost, ht_cost, mpisbgr_cost):
    return round(net_rm_cost + cutting + forging_conv_cost + ht_cost + mpisbgr_cost, 2)

def calc_profit(total_cost, profit_percent_decimal):
    # profit_percent_decimal must be decimal (0.10 == 10%)
    return round(total_cost * profit_percent_decimal, 2)

def calc_forge_shop_total(total_cost, profit):
    return round(total_cost + profit, 2)

def calc_wci_icc(forge_shop_total, wci_icc_rate_decimal):
    return round(forge_shop_total * wci_icc_rate_decimal, 2)

def calc_rejection_rm_conv(forge_shop_total, rejection_rate_decimal):
    return round(forge_shop_total * rejection_rate_decimal, 2)

def calc_sacrificial_forging_cost(total_cost, sacrificial_forging_rate_decimal):
    return round(total_cost * sacrificial_forging_rate_decimal, 2)

def calc_pieces_per_lot(net_wt):
    return round(3000 / net_wt)

def calc_testing(testing_charges_per_ht_lot, pieces_per_lot, customer_batch_qty):
    denominator = pieces_per_lot if pieces_per_lot < customer_batch_qty else customer_batch_qty
    return round(testing_charges_per_ht_lot / denominator, 2) if denominator > 0 else 0

def calc_freight_charges(freight_rate, net_wt):
    return round(freight_rate * net_wt, 2)

def calc_packaging(net_wt, pkg_rate):
    return round(net_wt * pkg_rate, 2)

def calc_die_block_cost_per_kg(wt_of_die_block, die_block_rate_per_kg):
    return round(wt_of_die_block * die_block_rate_per_kg, 2)

def calc_total_die_cost(die_block_cost_per_kg, sizing_shanking_cost, sinking_cost, tooling_cost):
    return round(die_block_cost_per_kg + sizing_shanking_cost + sinking_cost + tooling_cost, 2)

def calc_total_qty_production_capacity(no_of_sinks, die_life):
    return round(no_of_sinks * die_life, 0)

def calc_die_factor(total_die_cost, total_qty_production_capacity):
    return round(total_die_cost / total_qty_production_capacity, 2) if total_qty_production_capacity > 0 else 0

def calc_cost_per_piece(forge_shop_total, die_factor, wci_icc, rejection_rm_conv, sacrificial_forging_cost, testing, packaging, ndt_rs_per_piece):
    return round(
        forge_shop_total + die_factor + wci_icc + rejection_rm_conv +
        sacrificial_forging_cost + testing + packaging + ndt_rs_per_piece, 2
    )

def calc_unit_cost(cost_per_piece, freight_charges):
    return round(cost_per_piece + freight_charges, 2)

def calc_price_by_currency(unit_cost, currency_rate=1.0):
    return round(unit_cost / currency_rate, 2)

def calc_price_per_kg_supply_wt(price_by_currency, net_wt):
    return round(price_by_currency / net_wt, 2)

def calc_process_price_per_kg_output(forge_shop_total, cut_wt):
    return round(forge_shop_total / cut_wt, 2)

def calc_rfq_value_per_year(unit_cost, customer_rfq_qty_per_annual):
    return round(unit_cost * customer_rfq_qty_per_annual, 2)

def calc_rm_per_year(net_rm_cost, customer_rfq_qty_per_annual):
    return round(net_rm_cost * customer_rfq_qty_per_annual, 2)

def calc_conv_per_year(forging_conv_cost, customer_rfq_qty_per_annual):
    return round(forging_conv_cost * customer_rfq_qty_per_annual, 2)

def calc_scrap_per_year(flash_cost, customer_rfq_qty_per_annual):
    return round(flash_cost * customer_rfq_qty_per_annual, 2)

def calc_profit_per_year(profit, customer_rfq_qty_per_annual):
    return round(profit * customer_rfq_qty_per_annual, 2)

def calc_total_income_per_piece(total_cost, profit):
    return round(total_cost + profit, 2)

def calc_no_of_shift_per_year(customer_rfq_qty_per_annual, whf_shift_moq):
    return round(customer_rfq_qty_per_annual / whf_shift_moq, 2)

def calc_annual_tons(customer_rfq_qty, input_wt):
    return round((customer_rfq_qty * input_wt) / 1000, 2)

def calc_batch_qty(customer_batch_qty, input_wt):
    return round((customer_batch_qty * input_wt) / 1000, 2)

def calc_actual_conversion_basic(forging_conv_cost, profit):
    return round(forging_conv_cost + profit, 2)

def calc_actual_conversion_per_piece(forge_shop_total, net_rm_cost, cutting_cost, ht_cost, mpi_sb_gr_cost, ndt_rs_per_piece):
    return round(forge_shop_total - (net_rm_cost + cutting_cost + ht_cost + mpi_sb_gr_cost + ndt_rs_per_piece), 2)

def calc_actual_conversion_per_cut_wt(actual_conv_per_piece, cut_wt):
    return round(actual_conv_per_piece / cut_wt, 2)

def calc_actual_conversion_per_shift(customer_batch_qty, whf_shift_moq):
    return min(customer_batch_qty, whf_shift_moq)

def calc_no_of_shift_per_month(no_of_shift_per_year):
    return round(no_of_shift_per_year / 12, 2)

def calc_forging_development_cost(die_block_cost_per_kg, sizing_shanking_cost, sinking_cost, tooling_cost, sample_tryout_charges):
    return round(die_block_cost_per_kg + sizing_shanking_cost + sinking_cost + tooling_cost + sample_tryout_charges, 2)

def calc_total_development_cost(forging_development_cost):
    return forging_development_cost

def calc_tdc_inr_add_dev_charges(total_development_cost):
    return round((total_development_cost * 0.25) + total_development_cost, 2)

def calc_whf_shift_moq(cycle_time):
    return round((60 * 60 * 6) / cycle_time, 0)


# =========================
# Main pipeline
# =========================

def run_thirty_one_calculations(
    filepath,  # workbook path (we need this to fetch cutting rate)
    data, rm_cost_data, ht_rates_data,
    net_wt, cut_wt, input_wt, rm_grade, section
):
    """Run the full calculation set using final formulas & workbook-sourced rates."""

    # --- RM & HT selection (interactive) ---
    try:
        rm_rate, ht_process = get_rm_rate_interactive(rm_cost_data, rm_grade)
        print(f"Final RM Rate for Grade {rm_grade}: Rs. {rm_rate}/kg")
    except ValueError as e:
        print(f"Error: {e}")
        return None

    try:
        ht_rate = get_ht_rate_interactive(ht_rates_data, rm_grade, ht_process)
        print(f"Final HT Rate for Grade {rm_grade}: Rs. {ht_rate}/kg")
    except ValueError as e:
        print(f"Error: {e}")
        return None

    # --- Fixed Flash scrap rate (Rs/kg) ---
    flash_scrap_rate = 30.0

    # --- Cutting rate from workbook (no manual input) ---
    cutting_rate = load_cutting_rate(filepath)
    if cutting_rate is None:
        print("\nWARNING: Could not find 'Cutting rate RS/Kg' in workbook; defaulting to 0.")
        cutting_rate = 0.0
    print(f"Cutting Rate (Rs/Kg): {cutting_rate}")

    # --- Extract other inputs from 'DRAWING INPUT' (safe defaults) ---
    def _f(key, default=0.0):
        return float(data.get(key, default) if key in data else default)

    def _to_decimal(v):
        v = float(v)
        return v / 100.0 if v > 1 else v

    conv_rate = _f("Forging Conv Rate", 0)
    cycle_time = _f("Cycle Time", 1) or 1  # avoid div-by-zero
    mpisbgr_rate = _f("MPI/SB/GR Rate", 0)

    profit_percent = _to_decimal(_f("Profit Percent", 0.10))     # 10 -> 0.10
    wci_icc_rate = _to_decimal(_f("WCI/ICC rate", 0))
    rejection_rate = _to_decimal(_f("Rejection Rate", 0))
    sacrificial_forging_rate = _to_decimal(_f("Sacrificial Forging Rate", 0))

    testing_charges_per_ht_lot = _f("Testing Charges per HT lot", 0)
    customer_batch_qty = _f("Customer Batch Quantity", 1)
    freight_rate = _f("Freight Rate", 0)
    pkg_rate = _f("Pkg (Rs/kg)", 0)
    customer_rfq_qty_per_annual = _f("Customer RFQ qty per Annual", 0)
    ndt_rate_rskg = _f("NDT rate", 0)  # Rs/kg

    # --- WHF Shift MOQ ---
    whf_shift_moq = calc_whf_shift_moq(cycle_time)
    print(f"WHF Shift MOQ calculated: {whf_shift_moq} (from cycle time: {cycle_time})")

    # --- Die factor inputs (optional) ---
    wt_of_die_block = _f("Wt.of Die Block", 0)
    die_block_rate_per_kg = _f("Die Block Rate/KG", 0)
    sizing_shanking_cost = _f("Sizing, Shanking Cost", 0)
    sinking_cost = _f("Sinking cost", 0)
    tooling_cost = _f("Tooling cost", 0)
    no_of_sinks = _f("No. of Sinks", 0)
    die_life = _f(" Die life", _f("Die life", 0))

    # --- Core calculations ---
    yield_val = calc_yield(net_wt, cut_wt)
    rm_cost = calc_rm_cost(input_wt, rm_rate)
    flash_cost = calc_flash_cost(input_wt, net_wt, flash_scrap_rate)
    net_rm_cost = calc_net_rm_cost(rm_cost, flash_cost)

    cutting_rspc = calc_cutting(section, cutting_rate)
    forging_conv_cost = calc_forging_conv_cost(cut_wt, conv_rate)
    shift_tons = calc_shift_tons(whf_shift_moq, cut_wt)
    ht_cost = calc_ht_cost(net_wt, ht_rate)
    mpisbgr_cost = calc_mpisbgr_cost(net_wt, mpisbgr_rate)

    total_cost = calc_total_cost(net_rm_cost, cutting_rspc, forging_conv_cost, ht_cost, mpisbgr_cost)
    profit = calc_profit(total_cost, profit_percent)
    forge_shop_total = calc_forge_shop_total(total_cost, profit)

    wci_icc = calc_wci_icc(forge_shop_total, wci_icc_rate)
    rejection_rm_conv = calc_rejection_rm_conv(forge_shop_total, rejection_rate)
    sacrificial_forging_cost = calc_sacrificial_forging_cost(total_cost, sacrificial_forging_rate)

    pieces_per_lot = calc_pieces_per_lot(net_wt)
    testing = calc_testing(testing_charges_per_ht_lot, pieces_per_lot, customer_batch_qty)

    # NDT: Rs/kg -> Rs/pc
    ndt_rs_per_piece = round(ndt_rate_rskg * net_wt, 2)

    freight_charges = calc_freight_charges(freight_rate, net_wt)
    packaging = calc_packaging(net_wt, pkg_rate)

    # Die Factor
    die_block_cost_per_kg = calc_die_block_cost_per_kg(wt_of_die_block, die_block_rate_per_kg)
    total_die_cost = calc_total_die_cost(die_block_cost_per_kg, sizing_shanking_cost, sinking_cost, tooling_cost)
    total_qty_production_capacity = calc_total_qty_production_capacity(no_of_sinks, die_life)
    die_factor = calc_die_factor(total_die_cost, total_qty_production_capacity)

    cost_per_piece = calc_cost_per_piece(
        forge_shop_total, die_factor, wci_icc, rejection_rm_conv,
        sacrificial_forging_cost, testing, packaging, ndt_rs_per_piece
    )
    unit_cost = calc_unit_cost(cost_per_piece, freight_charges)
    price_by_currency = calc_price_by_currency(unit_cost)
    price_per_kg_supply_wt = calc_price_per_kg_supply_wt(price_by_currency, net_wt)
    process_price_per_kg_output = calc_process_price_per_kg_output(forge_shop_total, cut_wt)

    # Annuals
    rfq_value_per_year = calc_rfq_value_per_year(unit_cost, customer_rfq_qty_per_annual)
    rm_per_year = calc_rm_per_year(net_rm_cost, customer_rfq_qty_per_annual)
    conv_per_year = calc_conv_per_year(forging_conv_cost, customer_rfq_qty_per_annual)
    scrap_per_year = calc_scrap_per_year(flash_cost, customer_rfq_qty_per_annual)
    profit_per_year = calc_profit_per_year(profit, customer_rfq_qty_per_annual)
    total_income_per_piece = calc_total_income_per_piece(total_cost, profit)
    no_of_shift_per_year = calc_no_of_shift_per_year(customer_rfq_qty_per_annual, whf_shift_moq)

    # KPIs
    annual_tons = calc_annual_tons(customer_rfq_qty_per_annual, input_wt)
    batch_qty = calc_batch_qty(customer_batch_qty, input_wt)
    actual_conv_basic = calc_actual_conversion_basic(forging_conv_cost, profit)
    actual_conv_per_piece = calc_actual_conversion_per_piece(
        forge_shop_total, net_rm_cost, cutting_rspc, ht_cost, mpisbgr_cost, ndt_rs_per_piece
    )
    actual_conv_per_cut_wt = calc_actual_conversion_per_cut_wt(actual_conv_per_piece, cut_wt)
    actual_conv_per_shift = calc_actual_conversion_per_shift(customer_batch_qty, whf_shift_moq)
    no_of_shift_per_month = calc_no_of_shift_per_month(no_of_shift_per_year)

    # Display intermediate values (for debugging)
    print("\n=== CALCULATED INTERMEDIATE VALUES ===")
    print("-" * 50)
    print(f"Net Weight: {net_wt} kg")
    print(f"Cut Weight: {cut_wt} kg")
    print(f"Input Weight: {input_wt} kg")
    print(f"RM Grade: {rm_grade}")
    print(f"Section: {section}")
    print(f"Cycle Time: {cycle_time}")
    print(f"WHF Shift MOQ: {whf_shift_moq}")
    print(f"RM Rate: Rs. {rm_rate}/kg")
    print(f"HT Rate: Rs. {ht_rate}/kg")
    print(f"Flash Scrap Rate: {flash_scrap_rate} Rs/kg")
    print(f"Forging Conv Rate: Rs. {conv_rate}/kg")
    print(f"Cutting Rate (Rs/Kg): {cutting_rate}")
    print(f"MPI/SB/GR Rate: Rs. {mpisbgr_rate}/kg")
    print(f"Profit Percent (decimal): {profit_percent}")
    print(f"WCI/ICC Rate (decimal): {wci_icc_rate}")
    print(f"Rejection Rate (decimal): {rejection_rate}")
    print(f"Sacrificial Forging Rate (decimal): {sacrificial_forging_rate}")
    print(f"Testing Charges per HT lot: Rs. {testing_charges_per_ht_lot}")
    print(f"Customer Batch Quantity: {customer_batch_qty}")
    print(f"Freight Rate: Rs. {freight_rate}/kg")
    print(f"Packaging Rate: Rs. {pkg_rate}/kg")
    print(f"Customer RFQ qty per Annual: {customer_rfq_qty_per_annual}")
    print(f"NDT Rate (Rs/Kg): {ndt_rate_rskg} -> NDT Cost (Rs/Pc): {ndt_rs_per_piece}")

    return {
        "Yield": yield_val,
        "Input Wt (Calculated)": input_wt,
        "Cutting Rate (Rs/Kg)": cutting_rate,
        "RM Cost": rm_cost,
        "Flash Cost": flash_cost,
        "Net RM Cost": net_rm_cost,
        "Cutting": cutting_rspc,
        "Forging Conversion Cost": forging_conv_cost,
        "Shift tons": shift_tons,
        "HT Cost": ht_cost,
        "MPI/SB/GR Cost": mpisbgr_cost,
        "Total Cost": total_cost,
        "Profit": profit,
        "Forge Shop Total": forge_shop_total,
        "WCI/ICC": wci_icc,
        "Rejection on RM & Conversion": rejection_rm_conv,
        "Sacrificial Forging Cost": sacrificial_forging_cost,
        "No. of pieces in one lot": pieces_per_lot,
        "Testing": testing,
        "Freight Charges": calc_freight_charges(freight_rate, net_wt),
        "Packaging": packaging,
        "Die Block Cost per kg": die_block_cost_per_kg,
        "Total Die Cost": total_die_cost,
        "Total Qty Production Capacity": total_qty_production_capacity,
        "Die Factor": die_factor,
        "Cost per piece": cost_per_piece,
        "Unit Cost": unit_cost,
        "Price by currency": price_by_currency,
        "Price per kg on Supply Wt": price_per_kg_supply_wt,
        "Process Price per kg output": process_price_per_kg_output,
        "RFQ Value per Year": rfq_value_per_year,
        "RM per Year": rm_per_year,
        "Conv per Year": conv_per_year,
        "Scrap per Year": scrap_per_year,
        "Profit per Year": profit_per_year,
        "Total Income per Piece": total_income_per_piece,
        "No of shift per year": no_of_shift_per_year,
        "Annual Tons": annual_tons,
        "Batch Qty": batch_qty,
        "Actual Conversion Basic": actual_conv_basic,
        "Actual Conversion Per Piece": actual_conv_per_piece,
        "Actual Conversion Per Cut Wt": actual_conv_per_cut_wt,
        "Actual Conversion Per Shift": actual_conv_per_shift,
        "No of Shift Per Month": no_of_shift_per_month,
        "WHF Shift MOQ": whf_shift_moq,
    }


def export_to_excel(data_dict, output_path="thirty_one_formulae_output.xlsx"):
    """Export results to Excel."""
    df = pd.DataFrame([data_dict])
    df.to_excel(output_path, index=False)


# =========================
# CLI Entrypoint
# =========================

if __name__ == "__main__":
    # Point this to your workbook (e.g., 'master_rates.xlsx' or 'input_data.xlsx')
    filepath = "input_data.xlsx"

    print("Loading data from Excel file...")
    data = load_inputs(filepath)
    rm_cost_data = load_rm_cost_data(filepath)
    ht_rates_data = load_ht_rates_data(filepath)

    # Get user inputs
    net_wt, cut_wt, input_wt = get_user_inputs()
    rm_grade = get_rm_grade_input(rm_cost_data)
    section = get_section_input()

    print("\nInput Summary:")
    print(f"Net Wt: {net_wt} kg")
    print(f"Cut Wt: {cut_wt} kg")
    print(f"Input Wt: {input_wt:.2f} kg (calculated)")
    print(f"RM Grade: {rm_grade}")
    print(f"Section: {section} mm")

    # Run calculations
    results = run_thirty_one_calculations(
        filepath, data, rm_cost_data, ht_rates_data,
        net_wt, cut_wt, input_wt, rm_grade, section
    )

    if results:
        print("\n=== RESULTS ===")
        print("-" * 40)
        for key, value in results.items():
            print(f"{key}: {value}")

        export_to_excel(results, "thirty_one_formulae_output_new.xlsx")
        print("\nOutput saved to 'thirty_one_formulae_output_new.xlsx'")
    else:
        print("\nCalculation failed. Please check your inputs and try again.")
