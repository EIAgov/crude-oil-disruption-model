"""
Input Reader — reads disruption_parameters.xlsx, returns typed dataclasses.

Public API:
    load_scenario_params(path) -> ScenarioParams
    load_period_inputs(path, period) -> PeriodInputs   (period 0=Initial, 1-3=Corrections)
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6
import os
from dataclasses import dataclass
from datetime import date

from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Dataclasses
# ---------------------------------------------------------------------------

@dataclass
class ScenarioParams:
    """All scenario-level parameters from the Scenario tab."""
    scenario_name:        str
    disruption_date:      date

    crude_price_bau:         float   # $/Bbl, row 7
    total_consumption_cur:   float   # MMBD, row 10
    higher_elas_mult:        float   # row 16 (default 1.2)
    lower_elas_mult:         float   # row 17 (default 0.8)

    period0_months: int   # row 21
    corr1_months:   int   # row 22
    corr2_months:   int   # row 23
    corr3_months:   int   # row 24

    supply_caused:  bool  # row 27 (Y=supply, N=demand)
    short_term:     bool  # row 28 (Y=short-term, N=long-term)


@dataclass
class CommodityInputs:
    """Volume inputs for crude oil in one period."""
    supply_change:   float
    refinery_runs:   float
    spr_change:      float
    risk_premium:    float


@dataclass
class PeriodInputs:
    """All volume inputs for one disruption period."""
    period: int
    crude:  CommodityInputs


# ---------------------------------------------------------------------------
# Layout constants
# ---------------------------------------------------------------------------

SCENARIO_SHEET = "Scenario"
PERIOD_SHEETS  = ["InitialDisruption", "Correction1", "Correction2", "Correction3"]

PERIOD_COL_SUPPLY    = 2
PERIOD_COL_REF_RUNS  = 3
PERIOD_COL_SPR       = 4
PERIOD_COL_RISK_PREM = 5


# ---------------------------------------------------------------------------
# Public functions
# ---------------------------------------------------------------------------

def load_scenario_params(path: str) -> ScenarioParams:
    """Read the Scenario tab. Raises ValueError on bad/missing values."""
    _check_path(path)
    wb = load_workbook(os.path.realpath(path), data_only=True, read_only=True)
    _require_sheet(wb, SCENARIO_SHEET, path)
    ws = wb[SCENARIO_SHEET]

    def val(label):
        return _find_scenario_value(ws, label)

    scenario_name   = _to_str(val("Scenario Name"),   "Scenario Name")
    disruption_date = _parse_date(val("Disruption Date (MM/YYYY)"), "Disruption Date")
    crude_price     = _to_pos_float(val("Crude Oil Price"), "Crude Oil Price ($/Bbl)")
    total_cur       = _to_pos_float(val("Current Total Crude Oil Consumption"), "Current Total Consumption")  # noqa: E501
    higher_mult     = _to_pos_float(val("Higher Elasticity Multiplier"), "Higher Elasticity Multiplier")  # noqa: E501
    lower_mult      = _to_pos_float(val("Lower Elasticity Multiplier"),  "Lower Elasticity Multiplier")  # noqa: E501
    period0_months  = _to_nonneg_int(val("Period 0 — months from disruption date"), "Period 0 months")  # noqa: E501
    corr1_months    = _to_pos_int(val("Correction 1 — months from Period 0"),  "Correction 1 months")  # noqa: E501
    corr2_months    = _to_pos_int(val("Correction 2 — months from Correction 1"), "Correction 2 months")  # noqa: E501
    corr3_months    = _to_pos_int(val("Correction 3 — months from Correction 2"), "Correction 3 months")  # noqa: E501
    supply_caused   = _to_yn_bool(val("Supply disruption? (Y=supply-caused, N=demand-caused)"), "Supply/Demand Flag")  # noqa: E501
    short_term      = _to_yn_bool(val("Short-term disruption? (Y=hurricane-type, N=longer-term)"), "Short/Long-term Flag")  # noqa: E501

    wb.close()

    return ScenarioParams(
        scenario_name          = scenario_name,
        disruption_date        = disruption_date,
        crude_price_bau        = crude_price,
        total_consumption_cur  = total_cur,
        higher_elas_mult       = higher_mult,
        lower_elas_mult        = lower_mult,
        period0_months         = period0_months,
        corr1_months           = corr1_months,
        corr2_months           = corr2_months,
        corr3_months           = corr3_months,
        supply_caused          = supply_caused,
        short_term             = short_term,
    )


def load_period_inputs(path: str, period: int) -> PeriodInputs:
    """Read crude volume inputs for one period (0=Initial, 1-3=Corrections)."""
    if period not in range(4):
        raise ValueError(f"period must be 0-3, got {period}.")
    _check_path(path)
    sheet_name = PERIOD_SHEETS[period]
    wb = load_workbook(os.path.realpath(path), data_only=True, read_only=True)
    _require_sheet(wb, sheet_name, path)
    ws = wb[sheet_name]

    header_row = _find_header_row(ws, sheet_name)
    r = header_row
    n = f"{sheet_name}/Crude"
    supply   = _to_float_allow_neg(ws.cell(r, PERIOD_COL_SUPPLY).value,    f"{n} Supply")
    ref_runs = _to_float_allow_neg(ws.cell(r, PERIOD_COL_REF_RUNS).value,  f"{n} Refinery Runs")
    spr      = _to_float_allow_neg(ws.cell(r, PERIOD_COL_SPR).value,       f"{n} SPR")
    risk_prem= _to_float_allow_neg(ws.cell(r, PERIOD_COL_RISK_PREM).value, f"{n} Risk Premium")
    wb.close()

    return PeriodInputs(
        period=period,
        crude=CommodityInputs(supply, ref_runs, spr, risk_prem),
    )


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _check_path(path: str):
    abs_path = os.path.realpath(path)
    project_root = os.path.realpath(os.path.join(os.path.dirname(__file__), '..'))
    if not abs_path.startswith(project_root + os.sep):
        raise ValueError(f"Path '{path}' is outside the project directory.")
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Input file not found: '{abs_path}'.")


def _require_sheet(wb, sheet_name: str, path: str):
    if sheet_name not in wb.sheetnames:
        raise ValueError(
            f"Sheet '{sheet_name}' not found in '{path}'. "
            f"Available: {wb.sheetnames}"
        )


def _find_scenario_value(ws, label: str):
    """Return column-B value from the Scenario tab row whose column-A cell matches label."""
    for row in ws.iter_rows(min_row=1, max_row=50, min_col=1, max_col=2):
        if str(row[0].value).strip() == label:
            return row[1].value
    raise ValueError(
        f"Scenario tab: could not find row with label '{label}' in column A. "
        "Check that the Scenario tab layout has not been modified."
    )


def _find_header_row(ws, sheet_name: str) -> int:
    """Return the row number whose column-A cell equals 'Crude'."""
    for row in ws.iter_rows(min_row=1, max_row=20, min_col=1, max_col=1):
        if row[0].value == "Crude":
            return row[0].row
    raise ValueError(
        f"Could not find 'Crude' in column A of sheet '{sheet_name}'. "
        "Check that the period tab layout has not been modified."
    )


def _to_str(value, label: str) -> str:
    if value is None or str(value).strip() == "":
        raise ValueError(f"{label}: value is missing or blank.")
    return str(value).strip()


def _parse_date(value, label: str) -> date:
    """Accept MM/YYYY string or an Excel date serial."""
    if value is None:
        raise ValueError(f"{label}: value is missing.")
    if isinstance(value, date):
        return date(value.year, value.month, 1)
    s = str(value).strip()
    parts = s.split("/")
    if len(parts) == 2:
        try:
            m, y = int(parts[0]), int(parts[1])
            if 1 <= m <= 12 and 1900 <= y <= 2200:
                return date(y, m, 1)
        except ValueError:
            pass
    raise ValueError(f"{label}: expected MM/YYYY (e.g. 02/2026), got {repr(value)}.")


def _to_pos_float(value, label: str) -> float:
    if value is None:
        raise ValueError(f"{label}: value is missing.")
    try:
        result = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{label}: expected a number, got {repr(value)}.")
    if result <= 0:
        raise ValueError(f"{label}: must be > 0, got {result}.")
    return result


def _to_float_allow_neg(value, label: str) -> float:
    if value is None:
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{label}: expected a number, got {repr(value)}.")


def _to_nonneg_int(value, label: str) -> int:
    if value is None:
        raise ValueError(f"{label}: value is missing.")
    try:
        result = int(float(value))
    except (TypeError, ValueError):
        raise ValueError(f"{label}: expected a whole number, got {repr(value)}.")
    if result < 0:
        raise ValueError(f"{label}: must be >= 0, got {result}.")
    return result


def _to_pos_int(value, label: str) -> int:
    if value is None:
        raise ValueError(f"{label}: value is missing.")
    try:
        result = int(float(value))
    except (TypeError, ValueError):
        raise ValueError(f"{label}: expected a whole number, got {repr(value)}.")
    if result < 1:
        raise ValueError(f"{label}: must be >= 1, got {result}.")
    return result


def _to_yn_bool(value, label: str) -> bool:
    """Accept Y/N (case-insensitive). Raises ValueError for anything else."""
    if value is None:
        raise ValueError(f"{label}: value is missing.")
    s = str(value).strip().upper()
    if s in ("Y", "YES"):
        return True
    if s in ("N", "NO"):
        return False
    raise ValueError(f"{label}: expected Y or N, got {repr(value)}.")
