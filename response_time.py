import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# ── Sensor Specs ──────────────────────────────────────────────
# NoShok: 4-20 mA, 0-200 PSI, two 1K resistors in parallel = 500 Ohm
#   Voltage range: 4mA*500 = 2.0V  to  20mA*500 = 10.0V
NOSHOK_V_MIN = 2.0
NOSHOK_V_MAX = 10.0
NOSHOK_PSI_MAX = 200.0

# ASI-S696: 0.5-4.5V, 0-150 PSI
ASI_V_MIN = 0.5
ASI_V_MAX = 4.5
ASI_PSI_MAX = 150.0

TARGET_PSI = 88.2
DAQ_META_ROWS = 6


def voltage_to_psi_noshok(voltage):
    return max((voltage - NOSHOK_V_MIN) / (NOSHOK_V_MAX - NOSHOK_V_MIN) * NOSHOK_PSI_MAX, 0)


def voltage_to_psi_asi(voltage):
    return max((voltage - ASI_V_MIN) / (ASI_V_MAX - ASI_V_MIN) * ASI_PSI_MAX, 0)


def find_upward_crossings(series, target_psi):
    """Finds all indices where the series first crosses >= target_psi on an upward ramp."""
    crossings = []
    below = True
    for i in range(len(series)):
        if series.iloc[i] >= target_psi and below:
            crossings.append(i)
            below = False
        elif series.iloc[i] < target_psi:
            below = True
    return crossings


def find_response_time(csv_path: Path, target_psi: float = TARGET_PSI):
    """
    Reads a DAQ analog CSV, converts voltages to PSI for both sensors,
    finds every upward crossing of target_psi for each sensor (each cycle),
    and returns a list of cycle results.
    """
    df = pd.read_csv(csv_path, skiprows=DAQ_META_ROWS)

    if df.shape[1] < 4 or len(df) < 2:
        raise ValueError(f"CSV has unexpected format ({df.shape[1]} cols, {len(df)} rows): {csv_path.name}")

    # Column C = index 2 (NoShok), Column D = index 3 (ASI)
    df["NoShok_PSI"] = df.iloc[:, 2].apply(voltage_to_psi_noshok)
    df["ASI_PSI"] = df.iloc[:, 3].apply(voltage_to_psi_asi)

    noshok_crossings = find_upward_crossings(df["NoShok_PSI"], target_psi)
    asi_crossings = find_upward_crossings(df["ASI_PSI"], target_psi)

    if not noshok_crossings:
        raise ValueError(f"NoShok never reaches {target_psi} PSI in {csv_path.name}")
    if not asi_crossings:
        raise ValueError(f"ASI-S696 never reaches {target_psi} PSI in {csv_path.name}")

    # Pair up cycles — use the minimum count between the two sensors
    num_cycles = min(len(noshok_crossings), len(asi_crossings))

    cycles = []
    for i in range(num_cycles):
        n_idx = noshok_crossings[i]
        a_idx = asi_crossings[i]

        cycles.append({
            "noshok_sample": int(df.iloc[n_idx, 0]),
            "noshok_voltage": df.iloc[n_idx, 2],
            "noshok_psi": df.loc[n_idx, "NoShok_PSI"],
            "noshok_time": df.iloc[n_idx, 1],
            "asi_sample": int(df.iloc[a_idx, 0]),
            "asi_voltage": df.iloc[a_idx, 3],
            "asi_psi": df.loc[a_idx, "ASI_PSI"],
            "asi_time": df.iloc[a_idx, 1],
            "response_time": abs(df.iloc[a_idx, 1] - df.iloc[n_idx, 1]),
        })

    return cycles


def process_folder(folder_path: Path):
    """
    Finds the Analog CSV inside a DUT folder and calculates response time.
    Returns None if no Analog CSV is found.
    """
    for f in folder_path.iterdir():
        if f.is_file() and f.name.startswith("Analog") and f.suffix == ".csv":
            return find_response_time(f)
    return None


def process_all_folders(base_path: Path):
    """
    Iterates over all Group*_DUT* folders, processes each one.
    Returns a dict of results and a list of folders missing CSV files.
    """
    import re

    def natural_sort_key(path):
        """Sorts Group1_DUT0 before Group1_DUT1 before Group2_DUT0, etc."""
        parts = re.findall(r'(\d+)', path.name)
        return [int(p) for p in parts]

    results = {}
    missing_csv = []
    error_folders = []

    folders = sorted(
        [f for f in base_path.iterdir() if f.is_dir() and "Group" in f.name and "DUT" in f.name],
        key=natural_sort_key
    )

    if not folders:
        print("No Group_DUT folders found.")
        return results, missing_csv

    print(f"\nFound {len(folders)} folders:")
    for folder in folders:
        print(f"  {folder.name}")
    print()

    for folder in folders:
        try:
            result = process_folder(folder)
        except Exception as e:
            error_folders.append((folder.name, str(e)))
            print(f"  {folder.name} - ERROR: {e}")
            continue

        if result is None:
            missing_csv.append(folder.name)
            print(f"  {folder.name} - No Analog CSV found, skipping.")
        else:
            results[folder.name] = result
            print(f"  {folder.name} - {len(result)} cycle(s) found")

    return results, missing_csv, error_folders


def build_output_excel(results: dict, output_path: Path):
    """
    Creates the Response Time Data Excel file.
    Columns: A (label) | B (Cycle #) | C (DUT Name) | D (Sample #) | E (Output Voltage) | F (Pressure PSI) | G (Time s) | H (Response time)
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Response Time Data"

    # ── Styles ──
    header_fill = PatternFill("solid", start_color="FF4472C4")
    header_font_white = Font(name="Arial", bold=True, size=11, color="FFFFFF")
    data_font = Font(name="Arial", size=11)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    center = Alignment(horizontal="center", vertical="center")

    # ── Headers (Row 1) ──
    col_headers = ["", "Cycle #", "DUT Name", "Sample #", "Output Voltage", "Pressure (PSI)", "Time (s)", "Response time"]
    for col, h in enumerate(col_headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = center
        cell.border = thin_border

    # ── Column widths ──
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 12
    ws.column_dimensions["H"].width = 16

    row = 2
    for folder_name, cycles in results.items():
        for cycle_num, data in enumerate(cycles, start=1):
            label = f"{folder_name} Cycle {cycle_num}"

            # NoShok row
            ws.cell(row=row, column=1, value=label).font = data_font
            ws.cell(row=row, column=2, value=cycle_num).font = data_font
            ws.cell(row=row, column=3, value="NoShok").font = data_font
            ws.cell(row=row, column=4, value=data["noshok_sample"]).font = data_font
            ws.cell(row=row, column=5, value=round(data["noshok_voltage"], 4)).font = data_font
            ws.cell(row=row, column=6, value=round(data["noshok_psi"], 4)).font = data_font
            ws.cell(row=row, column=7, value=round(data["noshok_time"], 4)).font = data_font

            # ASI row
            ws.cell(row=row + 1, column=2, value=cycle_num).font = data_font
            ws.cell(row=row + 1, column=3, value="ASI-S696").font = data_font
            ws.cell(row=row + 1, column=4, value=data["asi_sample"]).font = data_font
            ws.cell(row=row + 1, column=5, value=round(data["asi_voltage"], 4)).font = data_font
            ws.cell(row=row + 1, column=6, value=round(data["asi_psi"], 4)).font = data_font
            ws.cell(row=row + 1, column=7, value=round(data["asi_time"], 4)).font = data_font
            ws.cell(row=row + 1, column=8, value=round(data["response_time"], 4)).font = data_font

            # Apply borders
            for r in range(row, row + 2):
                for c in range(1, 9):
                    ws.cell(row=r, column=c).border = thin_border
                    ws.cell(row=r, column=c).alignment = center

            row += 3  # blank row between cycles

    wb.save(output_path)
    return output_path