"""
Phase 5 — Output Writer

Formats results to the console and writes an Excel output file.

Public API
----------
print_results(results, params)
write_excel(results, params, output_dir)  -> str  (path written, or None if skipped)
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6
import os
import re

from input_reader import ScenarioParams
from model_engine import PeriodResult
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Colour palette (matches source workbook conventions)
# ---------------------------------------------------------------------------
GREEN_FILL  = PatternFill("solid", fgColor="E2EFDA")
BLUE_FILL   = PatternFill("solid", fgColor="BDD7EE")
GRAY_FILL   = PatternFill("solid", fgColor="D9D9D9")
ORANGE_FILL = PatternFill("solid", fgColor="FCE4D6")   # higher elasticity
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")   # lower elasticity
BOLD        = Font(bold=True)
HEADER_FONT = Font(bold=True, size=11)

# Human-readable labels for the four disruption periods, used in both
# the console table and the Excel output sheet titles.
PERIOD_LABELS = ["Initial Disruption", "Correction 1", "Correction 2", "Correction 3"]

# Console table widths. CONSOLE_COL_W must exceed the longest period label
# (18 chars, "Initial Disruption") so the header is never cut off.
CONSOLE_LABEL_W = 32
CONSOLE_COL_W = 20


DISCLAIMER = (
    "These results reflect user-provided inputs and assumptions. "
    "They do not represent an official EIA forecast or projection."
)


def _disclaimer(ws, row, last_col):
    """Write the disclaimer in a merged, wrapped, italic row spanning columns A..last_col."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    c = ws.cell(row=row, column=1, value=DISCLAIMER)
    c.font = Font(italic=True)
    c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 32


def _thin():
    s = Side(style="thin")
    return Border(left=s, right=s, top=s, bottom=s)


def _hdr(ws, row, col, value, fill=None, bold=True, wrap=False, number_format=None, align="left"):
    c = ws.cell(row=row, column=col, value=value)
    if fill:
        c.fill = fill
    if bold:
        c.font = Font(bold=True)
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal=align)
    else:
        c.alignment = Alignment(horizontal=align, vertical="center")
    if number_format:
        c.number_format = number_format
    c.border = _thin()
    return c


def _val(ws, row, col, value, fill=None, number_format="0.00", align="right"):
    c = ws.cell(row=row, column=col, value=value)
    if fill:
        c.fill = fill
    c.number_format = number_format
    c.alignment = Alignment(horizontal=align, vertical="center")
    c.border = _thin()
    return c


def _text(ws, row, col, value):
    """Write user-supplied text as a literal string, never as a formula.

    openpyxl stores any string starting with '=' as a live formula, so a
    scenario name from the input workbook could inject one into the results
    file. Use this helper for every cell whose text comes from the input file.
    """
    c = ws.cell(row=row, column=col, value=value)
    c.data_type = "s"
    return c


# ---------------------------------------------------------------------------
# Console output
# ---------------------------------------------------------------------------

def print_results(
    results: list, params: ScenarioParams, supply_caused: bool, short_term: bool
) -> None:
    """Print a formatted results table to the console."""
    table_w = CONSOLE_LABEL_W + CONSOLE_COL_W * len(results)
    SEP = "=" * (table_w + 2)
    sep = "-" * table_w

    print()
    print(SEP)
    print("  OIL MARKET DISRUPTION MODEL — RESULTS")
    print(SEP)
    print(f"  Scenario   : {params.scenario_name}")
    print(f"  Disruption : {params.disruption_date.strftime('%m/%Y')}")
    print(f"  Supply/Demand flag : {'Supply-caused' if supply_caused else 'Demand-caused'}")
    print(f"  Short-term flag    : {'Yes (hurricane-type)' if short_term else 'No (longer-term)'}")
    print(SEP)

    def row_line(label, values):
        line = f"  {label:<{CONSOLE_LABEL_W}}"
        for v in values:
            line += f"{v:>{CONSOLE_COL_W}.2f}"
        print(line)

    # Column headers: period name, then period-end date. Header and data
    # cells share CONSOLE_COL_W so the columns stay aligned.
    print(f"\n  {'':{CONSOLE_LABEL_W}}", end="")
    for r in results:
        print(f"{PERIOD_LABELS[r.period]:>{CONSOLE_COL_W}}", end="")
    print()
    print(f"  {'':{CONSOLE_LABEL_W}}", end="")
    for r in results:
        print(f"{r.period_end_date.strftime('%b %Y'):>{CONSOLE_COL_W}}", end="")
    print()
    print("  " + sep)

    print("\n  BAU PRICES ($/Bbl)")
    row_line("  Crude", [params.crude_price_bau for _ in results])

    print("\n  CRUDE OIL")
    row_line("  Total Impact ($/Bbl) [base]", [r.crude.total_impact for r in results])
    row_line("  New Price ($/Bbl)   [base]",  [r.crude.new_price    for r in results])

    print("\n  SENSITIVITY — HIGHER ELASTICITY (smaller impacts)")
    row_line("  Crude Impact ($/Bbl)", [r.crude_high.total_impact for r in results])
    row_line("  Crude New Price",      [r.crude_high.new_price    for r in results])

    print("\n  SENSITIVITY — LOWER ELASTICITY (larger impacts)")
    row_line("  Crude Impact ($/Bbl)", [r.crude_low.total_impact for r in results])
    row_line("  Crude New Price",      [r.crude_low.new_price    for r in results])

    print()
    print(SEP)


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------

def write_excel(results: list, params: ScenarioParams,
                supply_caused: bool, short_term: bool, output_dir: str) -> str | None:
    """
    Write results to an Excel file in *output_dir*.
    Filename: disruption_results_{scenario_slug}_{YYYYMM}.xlsx
    If the file already exists, asks the user whether to overwrite.
    Returns the path written, or None if the user declined.
    """
    # Build the output filename from the scenario name and disruption month
    # so each scenario run produces a distinct, identifiable file.
    slug = _make_slug(params.scenario_name)
    yyyymm = params.disruption_date.strftime("%Y%m")
    filename = f"disruption_results_{slug}_{yyyymm}.xlsx"
    out_path = os.path.join(output_dir, filename)

    if os.path.exists(out_path):
        answer = input(f"\nFile '{filename}' already exists in output/. Overwrite? (Yes/No): ")
        if answer.strip().upper() not in ("Y", "YES"):
            print("Output file not written.")
            return None

    os.makedirs(output_dir, exist_ok=True)

    # Build the workbook: one summary sheet showing all four periods side by
    # side, plus one detail sheet per period.
    wb = Workbook()
    _build_summary_sheet(wb.active, results, params, supply_caused, short_term)
    for r in results:
        ws = wb.create_sheet(title=_period_sheet_name(r.period))
        _build_period_sheet(ws, r, params)

    wb.save(out_path)
    print(f"\nResults written to: {out_path}")
    return out_path


# ---------------------------------------------------------------------------
# Summary sheet
# ---------------------------------------------------------------------------

def _build_summary_sheet(ws, results, params, supply_caused, short_term):
    # The summary sheet shows all four periods side by side.
    # Each period occupies three columns: Base, High Elas., Low Elas.
    ws.title = "Summary"
    ws.column_dimensions["A"].width = 36
    for i in range(4):
        ws.column_dimensions[get_column_letter(2 + i * 3)].width = 14
        ws.column_dimensions[get_column_letter(3 + i * 3)].width = 14
        ws.column_dimensions[get_column_letter(4 + i * 3)].width = 14

    # Title block
    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "Oil Market Disruption Model — Results Summary"
    c.font = HEADER_FONT
    c.fill = GREEN_FILL
    c.alignment = Alignment(horizontal="center")

    ws.cell(2, 1, "Scenario:").font = BOLD
    _text(ws, 2, 2, params.scenario_name)
    ws.cell(3, 1, "Disruption Date:").font = BOLD
    ws.cell(3, 2, params.disruption_date.strftime("%m/%Y"))
    ws.cell(4, 1, "Disruption Type:").font = BOLD
    ws.cell(4, 2, ("Supply-caused" if supply_caused else "Demand-caused") +
            (" | Short-term (hurricane-type)" if short_term else " | Longer-term"))
    _disclaimer(ws, 5, 13)

    # Period sub-headers (merged: Base | High | Low per period)
    NCOLS_PER_PERIOD = 3
    header_row = 6
    for i, r in enumerate(results):
        start_col = 2 + i * NCOLS_PER_PERIOD
        end_col   = start_col + NCOLS_PER_PERIOD - 1
        ws.merge_cells(start_row=header_row, start_column=start_col,
                       end_row=header_row, end_column=end_col)
        lbl = f"{PERIOD_LABELS[r.period]}\n{r.period_end_date.strftime('%b %Y')}"
        c = ws.cell(header_row, start_col, lbl)
        c.fill = GREEN_FILL
        c.font = BOLD
        c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        ws.row_dimensions[header_row].height = 30

    sub_row = 7
    for i in range(4):
        start_col = 2 + i * NCOLS_PER_PERIOD
        for j, lbl in enumerate(["Base", "High Elas.", "Low Elas."]):
            fills = [BLUE_FILL, ORANGE_FILL, YELLOW_FILL]
            _hdr(ws, sub_row, start_col + j, lbl, fill=fills[j], wrap=True, align="center")
    ws.row_dimensions[sub_row].height = 22

    _hdr(ws, sub_row, 1, "Metric", fill=GRAY_FILL, wrap=True)

    data_row = sub_row + 1

    def _section(title):
        nonlocal data_row
        ws.merge_cells(start_row=data_row, start_column=1, end_row=data_row, end_column=14)
        c = ws.cell(data_row, 1, title)
        c.fill = GRAY_FILL
        c.font = BOLD
        c.alignment = Alignment(horizontal="left")
        data_row += 1

    def _data_row(label, base_fn, high_fn, low_fn, fmt="0.00"):
        nonlocal data_row
        ws.cell(data_row, 1, label).alignment = Alignment(indent=1)
        for i, r in enumerate(results):
            sc = 2 + i * NCOLS_PER_PERIOD
            fills = [None, ORANGE_FILL, YELLOW_FILL]
            for j, (fn, fill) in enumerate(zip([base_fn, high_fn, low_fn], fills)):
                _val(ws, data_row, sc + j, fn(r), fill=fill, number_format=fmt)
        data_row += 1

    _section("Crude Oil")
    _data_row("Starting Price ($/Bbl)",
              lambda r: params.crude_price_bau,
              lambda r: params.crude_price_bau,
              lambda r: params.crude_price_bau)
    _data_row("Total Price Impact ($/Bbl)",
              lambda r: r.crude.total_impact,
              lambda r: r.crude_high.total_impact,
              lambda r: r.crude_low.total_impact)
    _data_row("New Price ($/Bbl)",
              lambda r: r.crude.new_price,
              lambda r: r.crude_high.new_price,
              lambda r: r.crude_low.new_price)


# ---------------------------------------------------------------------------
# Period detail sheet
# ---------------------------------------------------------------------------

def _build_period_sheet(ws, result: PeriodResult, params: ScenarioParams):
    ws.column_dimensions["A"].width = 30
    for col in "BCDE":
        ws.column_dimensions[col].width = 16

    label  = PERIOD_LABELS[result.period]
    end_dt = result.period_end_date.strftime("%B %Y")

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value = f"{label} — Period End: {end_dt}"
    c.font = HEADER_FONT
    c.fill = GREEN_FILL
    c.alignment = Alignment(horizontal="center")
    _disclaimer(ws, 2, 4)

    headers = ["Metric", "Base", "High Elas.", "Low Elas."]
    fills   = [GRAY_FILL, BLUE_FILL, ORANGE_FILL, YELLOW_FILL]
    for col, (h, f) in enumerate(zip(headers, fills), 1):
        _hdr(ws, 3, col, h, fill=f, wrap=True, align="center")
    ws.row_dimensions[3].height = 24

    rows = [
        ("Starting Price ($/Bbl)",
         params.crude_price_bau if result.period == 0 else None,
         params.crude_price_bau if result.period == 0 else None,
         params.crude_price_bau if result.period == 0 else None),
        ("Total Price Impact ($/Bbl)",
         result.crude.total_impact,
         result.crude_high.total_impact,
         result.crude_low.total_impact),
        ("New Price ($/Bbl)",
         result.crude.new_price,
         result.crude_high.new_price,
         result.crude_low.new_price),
    ]

    for r_offset, row_data in enumerate(rows):
        r = 4 + r_offset
        ws.cell(r, 1, row_data[0]).alignment = Alignment(indent=1)
        for col, val in enumerate(row_data[1:], 2):
            if val is not None:
                _val(ws, r, col, val)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _make_slug(scenario_name: str) -> str:
    """Convert scenario name to a safe filename component (max 40 chars).

    Keeps letters, digits, underscore, hyphen and '.' (so "1.0" stays "1.0").
    Path separators are stripped, so '.' cannot form a path-traversal segment.
    """
    slug = re.sub(r"[^\w\s.-]", "", scenario_name)
    slug = re.sub(r"\s+", "_", slug.strip())
    return slug[:40]


def _period_sheet_name(period: int) -> str:
    names = ["Initial", "Correction1", "Correction2", "Correction3"]
    return names[period]
