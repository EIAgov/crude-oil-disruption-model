"""
Model Engine — pure calculation, no file I/O.

Computes crude oil price impacts for the initial disruption period and
three correction periods at base, higher, and lower elasticity levels.

Public API:
    compute_period_dates(disruption_date, ...) -> list[date]
    compute_elasticities(short_term, higher_m, lower_m) -> (base, high, low)
    compute_period(params, period_inputs, prior, supply_caused, ...) -> PeriodResult
    run_model(params, all_period_inputs, supply_caused, short_term) -> list[PeriodResult]
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6
from dataclasses import dataclass
from datetime import date

from config import ELASTICITY_LONG_TERM, ELASTICITY_SHORT_TERM, PERIOD_END_DAY
from dateutil.relativedelta import relativedelta
from input_reader import PeriodInputs, ScenarioParams

# ---------------------------------------------------------------------------
# Dataclasses
# ---------------------------------------------------------------------------

@dataclass
class Elasticities:
    # Supply elasticity is positive; demand elasticity is negative.
    # These signs ensure a supply loss (negative volume) yields a positive
    # price impact when divided by the (negative) demand elasticity.
    crude_supply: float
    crude_demand: float


@dataclass
class CommodityResult:
    total_impact: float   # $/Bbl cumulative impact since disruption began
    new_price:    float   # $/Bbl BAU price + cumulative impact


@dataclass
class PeriodResult:
    period:          int
    period_end_date: date
    crude:      CommodityResult   # base elasticity
    crude_high: CommodityResult   # higher elasticity -> smaller impact
    crude_low:  CommodityResult   # lower elasticity  -> larger impact
    final_crude_consumption: float


# ---------------------------------------------------------------------------
# Public functions
# ---------------------------------------------------------------------------

def compute_period_dates(disruption_date: date,
                         period0_months: int = 0,
                         corr1_months: int = 1,
                         corr2_months: int = 1,
                         corr3_months: int = 1) -> list[date]:
    """
    Return four period-end dates (15th of the computed month).
    Each interval is months added to the previous reference point.
    Defaults (0,1,1,1) give consecutive monthly periods starting in the disruption month.
    """
    base = date(disruption_date.year, disruption_date.month, PERIOD_END_DAY)
    p0 = base + relativedelta(months=period0_months)
    p1 = p0   + relativedelta(months=corr1_months)
    p2 = p1   + relativedelta(months=corr2_months)
    p3 = p2   + relativedelta(months=corr3_months)
    return [p0, p1, p2, p3]


def compute_elasticities(
    short_term: bool, higher_mult: float, lower_mult: float
) -> tuple[Elasticities, Elasticities, Elasticities]:
    """
    Return (base, high, low) Elasticities.
    Short-term uses 0.20; long-term uses 0.10.
    High/Low are the base values scaled by higher_mult / lower_mult.
    """
    e = ELASTICITY_SHORT_TERM if short_term else ELASTICITY_LONG_TERM
    base = Elasticities(e, -e)
    high = Elasticities(base.crude_supply * higher_mult, base.crude_demand * higher_mult)
    low  = Elasticities(base.crude_supply * lower_mult,  base.crude_demand * lower_mult)
    return base, high, low


def compute_period(
    params:        ScenarioParams,
    period_inputs: PeriodInputs,
    prior:         PeriodResult | None,
    supply_caused: bool,
    elas_base:     Elasticities,
    elas_high:     Elasticities,
    elas_low:      Elasticities,
) -> PeriodResult:
    """
    Compute crude price impacts for one period.
    Pass prior=None for period 0; pass the preceding PeriodResult for corrections.
    """
    # Period 0 anchors to BAU; each correction chains from the prior period.
    # Each elasticity scenario chains from its own prior new price so the
    # three cases can diverge as the scenario progresses.
    if prior is None:
        start_crude_price      = params.crude_price_bau
        start_crude_price_high = params.crude_price_bau
        start_crude_price_low  = params.crude_price_bau
        low_supply_crude       = params.crude_price_bau
        start_crude_cons       = params.total_consumption_cur
        prior_crude_impact_base = prior_crude_impact_high = prior_crude_impact_low = 0.0
    else:
        start_crude_price      = prior.crude.new_price
        start_crude_price_high = prior.crude_high.new_price
        start_crude_price_low  = prior.crude_low.new_price
        # LOW elas supply dollar: Correction 1 uses prior BASE price;
        # Correction 2/3 use prior LOW price (mirrors original model behaviour).
        low_supply_crude = (
            prior.crude.new_price if prior.period == 0 else prior.crude_low.new_price
        )
        start_crude_cons        = prior.final_crude_consumption
        prior_crude_impact_base = prior.crude.total_impact
        prior_crude_impact_high = prior.crude_high.total_impact
        prior_crude_impact_low  = prior.crude_low.total_impact

    pi = period_inputs

    # SPR sign convention: draw (negative input) = supply; build (positive) = demand.
    spr_draw  = max(0.0, -pi.crude.spr_change)
    spr_build = max(0.0,  pi.crude.spr_change)
    total_crude_supply = pi.crude.supply_change + spr_draw
    total_crude_demand = spr_build + pi.crude.refinery_runs

    # Only the disruption side drives the price calculation.
    if supply_caused:
        net_crude_supply, net_crude_demand = total_crude_supply, 0.0
    else:
        net_crude_supply, net_crude_demand = 0.0, total_crude_demand

    final_crude_cons = start_crude_cons + pi.crude.refinery_runs

    crude_base = _crude_result(
        net_crude_supply, net_crude_demand, start_crude_cons,
        start_crude_price, pi.crude.risk_premium, elas_base,
        prior_crude_impact_base, params.crude_price_bau,
    )
    crude_high = _crude_result(
        net_crude_supply, net_crude_demand, start_crude_cons,
        start_crude_price_high, pi.crude.risk_premium, elas_high,
        prior_crude_impact_high, params.crude_price_bau,
    )
    crude_low = _crude_result(
        net_crude_supply, net_crude_demand, start_crude_cons,
        start_crude_price_low, pi.crude.risk_premium, elas_low,
        prior_crude_impact_low, params.crude_price_bau,
        start_price_supply=low_supply_crude,
    )

    return PeriodResult(
        period=period_inputs.period,
        period_end_date=None,
        crude=crude_base,
        crude_high=crude_high,
        crude_low=crude_low,
        final_crude_consumption=final_crude_cons,
    )


def run_model(
    params:            ScenarioParams,
    all_period_inputs: list[PeriodInputs],
    supply_caused:     bool,
    short_term:        bool,
) -> list[PeriodResult]:
    """Run all four periods and return list[PeriodResult]."""
    if len(all_period_inputs) != 4:
        raise ValueError(f"Expected 4 period inputs, got {len(all_period_inputs)}.")

    elas_base, elas_high, elas_low = compute_elasticities(
        short_term, params.higher_elas_mult, params.lower_elas_mult
    )
    period_dates = compute_period_dates(
        params.disruption_date,
        params.period0_months, params.corr1_months,
        params.corr2_months,   params.corr3_months,
    )

    results, prior = [], None
    for i, pi in enumerate(all_period_inputs):
        result = compute_period(params, pi, prior, supply_caused,
                                elas_base, elas_high, elas_low)
        result.period_end_date = period_dates[i]
        results.append(result)
        prior = result

    return results


# ---------------------------------------------------------------------------
# Internal helper
# ---------------------------------------------------------------------------

def _crude_result(
    net_supply: float, net_demand: float,
    consumption: float, start_price: float,
    risk_premium: float, elas: Elasticities,
    prior_impact: float, bau_price: float,
    start_price_supply: float | None = None,
) -> CommodityResult:
    """
    Four-step crude price impact formula for one period / one elasticity scenario.

    start_price_supply: price for the supply dollar; defaults to start_price.
    For LOW elas Correction 1, the supply dollar uses prior BASE price while
    the demand dollar uses prior LOW price (Correction 2/3 LOW use prior LOW for both).
    """
    if start_price_supply is None:
        start_price_supply = start_price

    # Steps 1-2: volume share -> price-change percentage.
    # Supply uses the demand elasticity (negative) so a supply loss -> positive %.
    supply_pct  = net_supply / consumption / elas.crude_demand
    demand_pct  = net_demand / consumption / elas.crude_supply

    # Steps 3-4: convert to dollars, accumulate, compute new price.
    incr_impact  = supply_pct * start_price_supply + demand_pct * start_price + risk_premium
    cumul_impact = incr_impact + prior_impact
    return CommodityResult(total_impact=cumul_impact, new_price=cumul_impact + bau_price)
