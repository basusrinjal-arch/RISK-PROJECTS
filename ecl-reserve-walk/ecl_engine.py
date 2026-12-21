"""
ecl_engine.py
=============
An IFRS 9 / Ind AS 109 expected-credit-loss engine for a retail loan book.

This is the accounting-reserve sibling of a Basel PD-LGD capital model:
the capital model integrates the *tail* of the loss distribution (WCDR at
99.9%), this engine integrates the *mean* (expected loss), point-in-time
and forward-looking.

Design
------
ECL(loan) = SUM over months t of
                marginal_PD(t) * LGD(t) * EAD(t) * DF(t)

with

  * marginal_PD(t) = S(t-1) * h(t)               (hazard / survival form)
  * h(t)           = h0 * seasoning(mob) * macro_scalar(year, scenario)
  * h0             = 1 - (1 - PD12_pit)^(1/12)   (constant monthly hazard
                                                  consistent with the
                                                  point-in-time 12m PD)
  * LGD(t)         = LGD_base(segment) * loan_lgd_mult * lgd_macro_scalar
  * EAD(t)         = annuity amortisation * prepayment decay, or
                     drawn + CCF * undrawn for revolving lines
  * DF(t)          = (1 + EIR)^(-t/12)           (discount at the loan's
                                                  effective interest rate)

Horizon is 12 months for Stage 1 and behavioural life for Stages 2 and 3.
Stage 3 loans are credit-impaired: PD = 1, so ECL = EAD * LGD discounted
over the expected recovery lag.

Everything is run under several macro scenarios and probability-weighted.
Because the loss function is convex in the macro variables, the weighted
ECL sits above the base-case ECL (Jensen's inequality).

Author: Srinjal Basu
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from typing import Dict, List

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------
# 1. Configuration
# ----------------------------------------------------------------------

MAX_MONTHS = 120          # behavioural-life cap (10 years)
SEGMENTS = ["Home Loan", "LAP", "Auto Loan", "Personal Loan", "Credit Card"]
REVOLVING = {"Credit Card"}
SECURED = {"Home Loan", "LAP", "Auto Loan"}


@dataclass(frozen=True)
class MacroPath:
    """One macro scenario: annual paths for the forecast horizon."""
    name: str
    unemployment: np.ndarray       # %, by forecast year
    gdp_growth: np.ndarray         # %, by forecast year
    hpi_growth: np.ndarray         # %, by forecast year


@dataclass(frozen=True)
class MacroSet:
    """Scenarios plus their probability weights and the TTC anchors."""
    paths: Dict[str, MacroPath]
    weights: Dict[str, float]
    unemployment_ttc: float = 7.4
    gdp_growth_ttc: float = 6.5
    hpi_growth_ttc: float = 5.0

    def check(self) -> None:
        total = sum(self.weights.values())
        if abs(total - 1.0) > 1e-9:
            raise ValueError(f"scenario weights sum to {total}, not 1")
        if set(self.weights) != set(self.paths):
            raise ValueError("weights and paths must cover the same scenarios")


@dataclass(frozen=True)
class ModelParams:
    """Everything a model recalibration can move."""
    lgd_base: Dict[str, float]
    ccf: Dict[str, float]                 # credit conversion factor, revolving
    beta_unemp: Dict[str, float]          # hazard sensitivity, per pp of gap
    beta_gdp: Dict[str, float]
    beta_hpi: Dict[str, float]            # LGD sensitivity, per pp of HPI gap
    lgd_stage3_uplift: float = 1.10       # loss severity once impaired
    recovery_lag_months: Dict[str, int] = field(default_factory=dict)
    lgd_floor: float = 0.02
    lgd_cap: float = 0.95
    # --- SICR / staging policy ---
    sicr_pd_ratio: float = 2.0            # relative PD deterioration trigger
    sicr_pd_abs: float = 0.005            # 50 bps absolute backstop
    dpd_stage2: int = 30                  # rebuttable presumption
    dpd_stage3: int = 90                  # default definition
    # --- reasonable & supportable forecast, then reversion ---
    rs_forecast_years: int = 2
    reversion_years: int = 1


@dataclass(frozen=True)
class OverlayParams:
    """Management overlays, expressed as a % uplift on modelled ECL."""
    rates: Dict[str, float]               # segment -> uplift, e.g. 0.06
    note: str = ""


# ----------------------------------------------------------------------
# 2. Macro scalars (the "satellite" model)
# ----------------------------------------------------------------------

def _reversion_weights(macro: MacroSet, params: ModelParams,
                       n_years: int) -> np.ndarray:
    """
    Weight on the macro overlay by forecast year.

    1.0 through the reasonable-and-supportable period, then a straight-line
    glide to 0 (full reversion to the through-the-cycle hazard) and 0
    thereafter. This is the CECL reversion mechanic; IFRS 9 practice does
    the same thing under a different name.
    """
    w = np.zeros(n_years)
    rs, rev = params.rs_forecast_years, max(params.reversion_years, 1)
    for y in range(n_years):
        if y < rs:
            w[y] = 1.0
        elif y < rs + rev:
            w[y] = 1.0 - (y - rs + 1) / rev
        else:
            w[y] = 0.0
    return w


def hazard_scalars(macro: MacroSet, params: ModelParams,
                   segment: str, n_years: int) -> Dict[str, np.ndarray]:
    """Per-scenario annual multiplier on the monthly default hazard."""
    out = {}
    w = _reversion_weights(macro, params, n_years)
    bu = params.beta_unemp[segment]
    bg = params.beta_gdp[segment]
    for name, path in macro.paths.items():
        u = _extend(path.unemployment, n_years, macro.unemployment_ttc)
        g = _extend(path.gdp_growth, n_years, macro.gdp_growth_ttc)
        raw = np.exp(bu * (u - macro.unemployment_ttc)
                     - bg * (g - macro.gdp_growth_ttc))
        out[name] = 1.0 + w * (raw - 1.0)
    return out


def lgd_scalars(macro: MacroSet, params: ModelParams,
                segment: str, n_years: int) -> Dict[str, np.ndarray]:
    """Per-scenario annual multiplier on LGD (collateral value channel)."""
    out = {}
    w = _reversion_weights(macro, params, n_years)
    bh = params.beta_hpi[segment]
    for name, path in macro.paths.items():
        h = _extend(path.hpi_growth, n_years, macro.hpi_growth_ttc)
        raw = 1.0 - bh * (h - macro.hpi_growth_ttc)
        out[name] = np.clip(1.0 + w * (raw - 1.0), 0.5, 2.0)
    return out


def _extend(arr: np.ndarray, n: int, tail_value: float) -> np.ndarray:
    """Extend a short annual path to n years with the TTC anchor."""
    if len(arr) >= n:
        return np.asarray(arr[:n], dtype=float)
    pad = np.full(n - len(arr), tail_value, dtype=float)
    return np.concatenate([np.asarray(arr, dtype=float), pad])


# ----------------------------------------------------------------------
# 3. Seasoning (vintage curve)
# ----------------------------------------------------------------------

def seasoning_curve(mob: np.ndarray) -> np.ndarray:
    """
    Multiplier on the hazard by months-on-book.

    Retail default hazards ramp up over the first 18-24 months, peak, then
    decline as the surviving population self-selects. Shape only; the level
    is set by the point-in-time PD.
    """
    mob = np.clip(mob, 0, None)
    return 0.45 + 1.05 * np.exp(-((mob - 20.0) / 26.0) ** 2) + 0.25 * np.exp(-mob / 60.0)


# ----------------------------------------------------------------------
# 4. Staging
# ----------------------------------------------------------------------

def assign_stage(tape: pd.DataFrame, params: ModelParams) -> pd.Series:
    """
    IFRS 9 staging.

      Stage 3  credit-impaired: 90+ DPD (default definition) or flagged
      Stage 2  significant increase in credit risk since origination:
               30+ DPD backstop, OR relative PD deterioration beyond the
               ratio trigger with an absolute floor, OR watchlist/forbearance
      Stage 1  everything else -> 12-month ECL
    """
    dpd = tape["dpd"].to_numpy()
    pd_now = tape["pd12_pit"].to_numpy()
    pd_orig = np.maximum(tape["pd12_orig"].to_numpy(), 1e-6)

    stage3 = (dpd >= params.dpd_stage3) | tape["impaired_flag"].to_numpy(bool)

    sicr_rel = (pd_now / pd_orig >= params.sicr_pd_ratio) & \
               (pd_now - pd_orig >= params.sicr_pd_abs)
    stage2 = (dpd >= params.dpd_stage2) | sicr_rel | \
             tape["watchlist_flag"].to_numpy(bool)

    stage = np.where(stage3, 3, np.where(stage2, 2, 1))
    return pd.Series(stage, index=tape.index, name="stage")


# ----------------------------------------------------------------------
# 5. EAD and discount paths
# ----------------------------------------------------------------------

def _annuity_factor(rate_m: np.ndarray, n: np.ndarray) -> np.ndarray:
    """Present value of 1 per period for n periods at monthly rate."""
    n = np.maximum(n, 1e-9)
    with np.errstate(divide="ignore", invalid="ignore"):
        af = np.where(rate_m > 1e-12,
                      (1.0 - (1.0 + rate_m) ** (-n)) / rate_m,
                      n)
    return af


def ead_path(tape: pd.DataFrame, params: ModelParams,
             months: np.ndarray) -> np.ndarray:
    """
    Exposure at default by month, shape (n_loans, n_months).

    Term loans amortise on an annuity schedule and decay further for
    prepayment. Revolving lines use drawn + CCF x undrawn, held broadly
    flat with a mild attrition drift.
    """
    n_loans = len(tape)
    n_months = len(months)
    t = months[None, :]                                   # (1, T)

    rate_m = (tape["eir"].to_numpy() / 12.0)[:, None]
    rem = tape["remaining_term_m"].to_numpy(dtype=float)[:, None]
    bal = tape["drawn_balance"].to_numpy(dtype=float)[:, None]
    cpr = tape["cpr_annual"].to_numpy(dtype=float)[:, None]

    rem_after = np.maximum(rem - t, 0.0)
    amort = _annuity_factor(rate_m, rem_after) / np.maximum(
        _annuity_factor(rate_m, rem), 1e-9)
    prepay = (1.0 - cpr) ** (t / 12.0)
    term_ead = bal * amort * prepay

    is_rev = tape["segment"].isin(REVOLVING).to_numpy()[:, None]
    ccf = np.array([params.ccf.get(s, 0.0) for s in tape["segment"]])[:, None]
    undrawn = tape["undrawn_limit"].to_numpy(dtype=float)[:, None]
    rev_ead = (bal + ccf * undrawn) * (0.985 ** (t / 12.0 * 12.0 / 12.0))

    return np.where(is_rev, rev_ead, term_ead)


def discount_path(tape: pd.DataFrame, months: np.ndarray) -> np.ndarray:
    eir = tape["eir"].to_numpy(dtype=float)[:, None]
    t = months[None, :]
    return (1.0 + eir) ** (-t / 12.0)


# ----------------------------------------------------------------------
# 6. The ECL calculation
# ----------------------------------------------------------------------

def compute_ecl(tape: pd.DataFrame,
                macro: MacroSet,
                params: ModelParams,
                overlays: OverlayParams | None = None,
                return_detail: bool = False):
    """
    Loan-level ECL, probability-weighted across scenarios.

    Returns a DataFrame with one row per loan: stage, modelled ECL by
    scenario, weighted modelled ECL, overlay and total ECL.
    """
    macro.check()
    tape = tape.copy()
    tape["stage"] = assign_stage(tape, params)

    months = np.arange(1, MAX_MONTHS + 1)
    n_years = int(np.ceil(MAX_MONTHS / 12))
    year_index = ((months - 1) // 12)                     # 0-based year

    ead = ead_path(tape, params, months)
    dfac = discount_path(tape, months)

    # horizon mask: 12 months for Stage 1, behavioural life otherwise
    stage = tape["stage"].to_numpy()
    life = np.minimum(tape["remaining_term_m"].to_numpy(dtype=float),
                      MAX_MONTHS)
    horizon = np.where(stage == 1, 12.0, life)[:, None]
    in_horizon = (months[None, :] <= horizon)

    # base monthly hazard consistent with the point-in-time 12m PD
    pd12 = np.clip(tape["pd12_pit"].to_numpy(dtype=float), 1e-6, 0.999)
    h0 = (1.0 - (1.0 - pd12) ** (1.0 / 12.0))[:, None]
    mob = tape["months_on_book"].to_numpy(dtype=float)[:, None] + months[None, :]
    season = seasoning_curve(mob)
    season = season / seasoning_curve(
        tape["months_on_book"].to_numpy(dtype=float)[:, None] + 6.0)

    seg = tape["segment"].to_numpy()
    lgd_base = np.array([params.lgd_base[s] for s in seg], dtype=float)
    lgd_loan = np.clip(lgd_base * tape["lgd_mult"].to_numpy(dtype=float),
                       params.lgd_floor, params.lgd_cap)

    scen_ecl = {}
    for scen in macro.paths:
        ecl_s = np.zeros(len(tape))
        for segment in np.unique(seg):
            m = (seg == segment)
            if not m.any():
                continue
            hz = hazard_scalars(macro, params, segment, n_years)[scen]
            lz = lgd_scalars(macro, params, segment, n_years)[scen]
            hz_m = hz[year_index][None, :]
            lz_m = lz[year_index][None, :]

            h = np.clip(h0[m] * season[m] * hz_m, 0.0, 0.9)
            surv = np.cumprod(1.0 - h, axis=1)
            surv_prev = np.concatenate(
                [np.ones((m.sum(), 1)), surv[:, :-1]], axis=1)
            marg_pd = surv_prev * h

            lgd_t = np.clip(lgd_loan[m][:, None] * lz_m,
                            params.lgd_floor, params.lgd_cap)
            contrib = marg_pd * lgd_t * ead[m] * dfac[m] * in_horizon[m]
            ecl_s[m] = contrib.sum(axis=1)

        # Stage 3: credit-impaired, PD = 1, loss = EAD x severity, discounted
        # over the expected recovery lag
        s3 = (stage == 3)
        if s3.any():
            lag_map = {s: params.recovery_lag_months.get(s, 18)
                       for s in np.unique(seg)}
            lz0 = {s: lgd_scalars(macro, params, s, n_years)[scen][0]
                   for s in np.unique(seg)}
            lag = np.array([lag_map[s] for s in seg[s3]], dtype=float)
            lz_now = np.array([lz0[s] for s in seg[s3]], dtype=float)
            sev = np.clip(lgd_loan[s3] * params.lgd_stage3_uplift * lz_now,
                          params.lgd_floor, params.lgd_cap)
            eir3 = tape["eir"].to_numpy(dtype=float)[s3]
            ecl_s[s3] = (tape["drawn_balance"].to_numpy(dtype=float)[s3]
                         * sev * (1.0 + eir3) ** (-lag / 12.0))

        scen_ecl[scen] = ecl_s

    out = pd.DataFrame({"loan_id": tape["loan_id"].to_numpy(),
                        "segment": seg,
                        "stage": stage})
    weighted = np.zeros(len(tape))
    for scen, w in macro.weights.items():
        out[f"ecl_{scen.lower()}"] = scen_ecl[scen]
        weighted += w * scen_ecl[scen]
    out["ecl_modelled"] = weighted

    if overlays is not None:
        rate = np.array([overlays.rates.get(s, 0.0) for s in seg])
        out["overlay"] = weighted * rate
    else:
        out["overlay"] = 0.0
    out["ecl_total"] = out["ecl_modelled"] + out["overlay"]

    out["ead"] = np.where(
        tape["segment"].isin(REVOLVING).to_numpy(),
        tape["drawn_balance"].to_numpy()
        + np.array([params.ccf.get(s, 0.0) for s in seg])
        * tape["undrawn_limit"].to_numpy(),
        tape["drawn_balance"].to_numpy())

    if return_detail:
        return out, tape
    return out


def summarise(ecl: pd.DataFrame) -> pd.DataFrame:
    """Segment x stage summary with coverage ratios."""
    g = ecl.groupby(["segment", "stage"], as_index=False).agg(
        loans=("loan_id", "count"),
        ead=("ead", "sum"),
        ecl_modelled=("ecl_modelled", "sum"),
        overlay=("overlay", "sum"),
        ecl_total=("ecl_total", "sum"))
    g["coverage_pct"] = 100.0 * g["ecl_total"] / g["ead"].replace(0, np.nan)
    return g
