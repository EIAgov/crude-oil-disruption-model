"""
One-time setup script. Run once to generate the pre-populated input file in input/.
Edit that file for each new scenario; do not re-run this script unless you want
to reset inputs to the example defaults.
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

INPUT_DIR = os.path.join(os.path.dirname(__file__), '..', 'input')

# ---------------------------------------------------------------------------
# Shared style helpers
# ---------------------------------------------------------------------------
# Colour convention used throughout the workbook:
#   Blue   = cell the analyst should edit
#   Gray   = reference value, do not edit
#   Green  = section header label
#   Yellow = instructional note for the analyst
BLUE_FILL   = PatternFill("solid", fgColor="BDD7EE")   # user-editable
GRAY_FILL   = PatternFill("solid", fgColor="D9D9D9")   # reference / do not edit
GREEN_FILL  = PatternFill("solid", fgColor="E2EFDA")   # section label
YELLOW_FILL = PatternFill("solid", fgColor="FFFF99")   # caution / note
HEADER_FONT = Font(bold=True, size=11)

def _thin_border():
    s = Side(style='thin')
    return Border(left=s, right=s, top=s, bottom=s)

def _note(ws, row, col, text):
    cell = ws.cell(row=row, column=col, value=text)
    cell.fill = YELLOW_FILL
    cell.font = Font(italic=True, size=9)
    cell.alignment = Alignment(wrap_text=True)


# ---------------------------------------------------------------------------
# disruption_parameters.xlsx
# ---------------------------------------------------------------------------
def _param_row(ws, row, label, value, unit="", editable=True, fmt=None):
    """Write a labelled parameter row: col A=label, col B=value, col C=unit."""
    lc = ws.cell(row=row, column=1, value=label)
    lc.font = Font(bold=False)
    lc.alignment = Alignment(wrap_text=True)
    vc = ws.cell(row=row, column=2, value=value)
    vc.fill = BLUE_FILL if editable else GRAY_FILL
    vc.border = _thin_border()
    if fmt:
        vc.number_format = fmt
    uc = ws.cell(row=row, column=3, value=unit)
    uc.font = Font(italic=True, color="595959")


def _section_header(ws, row, text, ncols=8):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = GREEN_FILL
    c.font = Font(bold=True)
    c.alignment = Alignment(horizontal='left')


def build_scenario_tab(ws) -> None:
    """Populate the Scenario tab with scenario-level parameters and formatting."""
    # The Scenario tab holds all parameters that apply across the full
    # scenario — prices, consumption figures, elasticity multipliers, and
    # the period-spacing intervals. The analyst edits this tab before each run.
    ws.column_dimensions['A'].width = 50
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 16

    ws.merge_cells("A1:C1")
    c = ws["A1"]
    c.value = "SCENARIO PARAMETERS — edit default values in blue cells only"
    c.font = HEADER_FONT
    c.fill = GREEN_FILL

    # Section 1: Scenario identification
    _section_header(ws, 2, "Scenario Identification", 3)
    _param_row(ws, 3, "Scenario Name", "Loss of 1.0 MMBD sample production", "text")
    _param_row(ws, 4, "Disruption Date (MM/YYYY)", "11/2026", "MM/YYYY")

    # Section 2: Pre-disruption (BAU) crude oil price
    _section_header(ws, 6, "BAU (Pre-Disruption) Price", 3)
    _param_row(ws, 7, "Crude Oil Price", 100.00, "$/Bbl", fmt='0.00')

    # Section 3: Consumption figures used in the price-impact formula.
    # The current total is the denominator; the historical reference rows are
    # display-only context (not read by the program).
    _section_header(ws, 9, "Global Consumption", 3)
    _param_row(ws, 10, "Current Total Crude Oil Consumption",               100.00, "MMBD", fmt='0.00')  # noqa: E501
    _param_row(ws, 11, "Historical Reference: Total Crude Oil Consumption", 100.00, "MMBD", fmt='0.00')  # noqa: E501
    _param_row(ws, 12, "Historical Reference Year (label only)", 2024, "year")
    _note(ws, 13, 1,
          "Rows 10-12: update each year. "
          "Row 10 is used in the price-impact formula. "
          "Rows 11-12 are reference context only — not read by the program.")

    # Section 4: Elasticity multipliers for the high/low sensitivity cases.
    # Base elasticities are chosen by the Short-term flag in row 28 (0.10
    # long-term, 0.20 short-term). The multipliers here scale them up or down.
    _section_header(ws, 15, "Elasticity Multipliers", 3)
    _param_row(ws, 16, "Higher Elasticity Multiplier", 1.2, "x base", fmt='0.0')
    _param_row(ws, 17, "Lower Elasticity Multiplier",  0.8, "x base", fmt='0.0')
    _note(ws, 18, 1,
          "Default: 1.2 / 0.8 (120%/80% of base elasticity). "
          "Base elasticities: crude 0.10/0.10 (long-term) or 0.20/0.20 (short-term). "
          "Set by the Short-term disruption Y/N cell in row 28.")

    # Section 5: Period-spacing intervals.
    # Each value is the number of months from the prior reference point to
    # the next period-end date. Defaults (0,1,1,1) give consecutive monthly
    # periods starting in the disruption month.
    _section_header(ws, 20, "Period End Date Intervals", 3)
    _param_row(ws, 21, "Period 0 — months from disruption date",   0, "months", fmt='0')
    _param_row(ws, 22, "Correction 1 — months from Period 0",      1, "months", fmt='0')
    _param_row(ws, 23, "Correction 2 — months from Correction 1",  1, "months", fmt='0')
    _param_row(ws, 24, "Correction 3 — months from Correction 2",  1, "months", fmt='0')
    _note(ws, 25, 1,
          "Each value is the number of months from the previous reference point to "
          "this period's end date (always the 15th of the computed month). "
          "Period 0 default of 0 means the period ends in the disruption month itself. "
          "Correction defaults of 1 give consecutive monthly periods. "
          "Example (Strait of Hormuz): Period 0 = 6, C1 = 12, C2 = 6, C3 = 12.")

    # Section 6: Disruption classification.
    # These two flags replace the interactive prompts formerly asked at runtime.
    _section_header(ws, 26, "Disruption Classification", 3)
    _param_row(ws, 27, "Supply disruption? (Y=supply-caused, N=demand-caused)", "Y", "Y/N")
    _param_row(ws, 28, "Short-term disruption? (Y=hurricane-type, N=longer-term)", "N", "Y/N")
    _note(ws, 29, 1,
          "Supply flag: Y means the price impact is driven by a supply-side event "
          "(production loss, embargo). N means a demand-side event (economic shock). "
          "Short-term flag: Y uses 0.20 elasticity; N uses 0.10 elasticity.")


PERIOD_COLS = [
    # (col_idx, header, unit, col_width)
    (1, "Commodity",                       "",       16),
    (2, "Supply More/(Less)",              "MMBD",   16),
    (3, "Refinery Runs Incr/(Decr)",       "MMBD",   18),
    (4, "SPR Build/(Draw)",                "MMBD",   16),
    (5, "Risk Premium",                    "$/Bbl",  16),
]

# Sample initial disruption values (Crude: supply -1, refinery runs -1; rest zero)
INITIAL_VALUES  = {"Crude": [-1.0, -1.0, 0.0, 0.0]}
CORRECTION_VALUES = {"Crude": [0.0, 0.0, 0.0, 0.0]}


def build_period_tab(ws, period_label: str, values: dict, is_correction: bool = False) -> None:
    """Populate one period tab (InitialDisruption or Correction 1-3) with headers and input cells."""  # noqa: E501
    for col_idx, header, unit, col_w in PERIOD_COLS:
        ws.column_dimensions[get_column_letter(col_idx)].width = col_w

    # Title
    ws.merge_cells("A1:E1")
    c = ws["A1"]
    c.value = (f"{period_label} — INCREMENTAL Volume Impacts"
               if is_correction else f"{period_label} — Volume Impacts")
    c.font = HEADER_FONT
    c.fill = GREEN_FILL

    # Note for correction tabs
    if is_correction:
        ws.merge_cells("A2:E2")
        _note(ws, 2, 1,
              "Enter INCREMENTAL changes only — not cumulative totals. "
              "Example: if initial crude loss is -0.5 MMBD and you want a total of -0.8 MMBD "
              "in this period, enter -0.3 here.")
        hdr_row = 4
    else:
        hdr_row = 3

    # Column headers
    for col_idx, header, unit, _ in PERIOD_COLS:
        cell = ws.cell(
            row=hdr_row, column=col_idx, value=f"{header}\n({unit})" if unit else header
        )
        cell.fill = GRAY_FILL
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
    ws.row_dimensions[hdr_row].height = 30

    # Data row — crude only
    r = hdr_row + 1
    ws.cell(row=r, column=1, value="Crude").font = Font(bold=True)
    for col_idx, val in enumerate(values["Crude"], start=2):
        cell = ws.cell(row=r, column=col_idx, value=val)
        cell.fill = BLUE_FILL
        cell.number_format = '0.0000'
        cell.border = _thin_border()

    # Notes row
    note_row = hdr_row + 3
    if not is_correction:
        _note(ws, note_row, 1,
              "Refinery Runs = change in crude demand from refinery run changes (hurricanes, outages). "  # noqa: E501
              "SPR Draw = negative value; SPR Build = positive value.")


def build_disruption_params() -> None:
    """Build and save disruption_parameters.xlsx with the example default values."""
    # Build the disruption_parameters.xlsx workbook.
    # Tab 1 holds scenario-level settings; tabs 2-5 hold the volume inputs
    # for the initial disruption period and each of the three corrections.
    wb = Workbook()

    ws_scenario = wb.active
    ws_scenario.title = "Scenario"
    build_scenario_tab(ws_scenario)

    # The initial disruption tab is pre-loaded with example values
    # (-1.0 MMBD supply loss, -1.0 MMBD refinery runs reduction).
    # The three correction tabs start at zero — no incremental changes.
    period_specs = [
        ("InitialDisruption", INITIAL_VALUES,    False),
        ("Correction1",       CORRECTION_VALUES, True),
        ("Correction2",       CORRECTION_VALUES, True),
        ("Correction3",       CORRECTION_VALUES, True),
    ]
    for tab_name, vals, is_corr in period_specs:
        ws = wb.create_sheet(title=tab_name)
        build_period_tab(ws, tab_name, vals, is_correction=is_corr)

    out_path = os.path.join(INPUT_DIR, 'disruption_parameters.xlsx')
    if os.path.isfile(out_path):
        answer = input(f"  '{out_path}' already exists. Overwrite? [Y/N]: ").strip().upper()
        if answer not in ("Y", "YES"):
            print("  No changes made.")
            return
    wb.save(out_path)
    print(f"  Created: {out_path}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
if __name__ == '__main__':
    os.makedirs(INPUT_DIR, exist_ok=True)
    print("Creating input files...")
    build_disruption_params()
    print("Done. Edit the blue cells in disruption_parameters.xlsx before running the model.")
