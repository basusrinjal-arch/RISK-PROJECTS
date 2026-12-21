"""
build_portfolio.py
==================
Generates a synthetic Indian retail loan book at two quarter-ends
(2027Q1 and 2027Q2) and the macro / model / overlay states that go with
each, so the change in the reserve can be attributed to its drivers.

Amounts are in INR lakh (1 lakh = 100,000). Reporting converts to crore.

The two snapshots differ in every dimension a real reserve moves on:

  write-offs        Stage 3 loans charged off during the quarter
  book              repayments, closures and new originations
  credit quality    DPD roll, point-in-time PD refresh, stage migration
  collateral / LGD  security revaluation feeding loan-level LGD
  macro             scenario paths deepen and the weights shift
  model             LGD and CCF recalibration signed off in the quarter
  overlay           management overlays added and released

Each of those is stored as a separate block of columns so the ECL engine
can be re-run with any subset of them switched on. That is what makes a
clean driver bridge (and a Shapley attribution) possible.
"""

from __future__ import annotations

import numpy as np
import pandas as pd

from ecl_engine import MacroPath, MacroSet, ModelParams, OverlayParams

RNG = np.random.default_rng(20270630)

# ----------------------------------------------------------------------
# Segment design
# ----------------------------------------------------------------------

SEG_SPEC = {
    #                n    bal_mu bal_sd  term  eir    pd12   lgd   cpr
    "Home Loan":    dict(n=3450, bal_mu=3.34, bal_sd=0.45, term=(96, 120),
                         eir=0.086, pd12=0.009, cpr=0.09),
    "LAP":          dict(n=1440,  bal_mu=3.50, bal_sd=0.55, term=(72, 120),
                         eir=0.104, pd12=0.022, cpr=0.07),
    "Auto Loan":    dict(n=2580,  bal_mu=1.75, bal_sd=0.40, term=(30, 54),
                         eir=0.095, pd12=0.018, cpr=0.05),
    "Personal Loan":dict(n=4260, bal_mu=1.05, bal_sd=0.45, term=(18, 46),
                         eir=0.156, pd12=0.045, cpr=0.04),
    "Credit Card":  dict(n=2670,  bal_mu=-0.55, bal_sd=0.60, term=(36, 36),
                         eir=0.340, pd12=0.066, cpr=0.00),
}


def _q1_tape() -> pd.DataFrame:
    rows = []
    lid = 100000
    for seg, s in SEG_SPEC.items():
        n = s["n"]
        bal = np.exp(RNG.normal(s["bal_mu"], s["bal_sd"], n))
        bal = np.clip(bal, 0.05, None)
        term = RNG.integers(s["term"][0], s["term"][1] + 1, n)
        mob = RNG.integers(1, np.maximum(term // 2, 2) + 1, n)
        remaining = np.maximum(term - mob, 3)

        # point-in-time 12m PD: segment level x borrower heterogeneity
        pd_pit = np.clip(s["pd12"] * np.exp(RNG.normal(0, 0.55, n)),
                         0.0008, 0.75)
        # PD at origination, used for the SICR test
        pd_orig = np.clip(pd_pit * np.exp(RNG.normal(-0.18, 0.35, n)),
                          0.0005, 0.60)

        # delinquency: most current, a tail rolling through the buckets
        u = RNG.random(n)
        base_bad = {"Home Loan": 0.035, "LAP": 0.060, "Auto Loan": 0.055,
                    "Personal Loan": 0.105, "Credit Card": 0.135}[seg]
        dpd = np.zeros(n, dtype=int)
        dpd = np.where(u < base_bad * 0.42, RNG.integers(30, 60, n), dpd)
        dpd = np.where(u < base_bad * 0.24, RNG.integers(60, 90, n), dpd)
        dpd = np.where(u < base_bad * 0.13, RNG.integers(90, 240, n), dpd)

        lgd_mult = np.clip(RNG.normal(1.0, 0.13, n), 0.55, 1.55)

        if seg == "Credit Card":
            limit = bal / np.clip(RNG.beta(2.2, 3.0, n), 0.05, 0.95)
            undrawn = np.maximum(limit - bal, 0.0)
        else:
            undrawn = np.zeros(n)

        rows.append(pd.DataFrame({
            "loan_id": [f"L{lid + i}" for i in range(n)],
            "segment": seg,
            "region": RNG.choice(["North", "South", "West", "East"], n,
                                 p=[0.28, 0.27, 0.30, 0.15]),
            "drawn_balance": bal,
            "undrawn_limit": undrawn,
            "remaining_term_m": remaining.astype(float),
            "months_on_book": mob.astype(float),
            "eir": s["eir"] + RNG.normal(0, 0.004, n),
            "cpr_annual": s["cpr"],
            "pd12_pit": pd_pit,
            "pd12_orig": pd_orig,
            "dpd": dpd,
            "lgd_mult": lgd_mult,
            "watchlist_flag": RNG.random(n) < 0.012,
            "impaired_flag": False,
        }))
        lid += n
    tape = pd.concat(rows, ignore_index=True)
    tape["vintage_year"] = 2027 - np.ceil(tape["months_on_book"] / 12).astype(int)
    return tape


# ----------------------------------------------------------------------
# Quarter-on-quarter evolution
# ----------------------------------------------------------------------

# Point-in-time PD refresh: the quarter's credit deterioration, by segment.
PD_REFRESH = {"Home Loan": 1.006, "LAP": 1.017, "Auto Loan": 1.013,
              "Personal Loan": 1.038, "Credit Card": 1.045}

# Collateral revaluation feeding loan-level LGD.
LGD_REFRESH = {"Home Loan": 1.018, "LAP": 1.042, "Auto Loan": 1.030,
               "Personal Loan": 1.00, "Credit Card": 1.00}

# New business as a % of opening loan count.
NEW_BUSINESS = {"Home Loan": 0.075, "LAP": 0.070, "Auto Loan": 0.080,
                "Personal Loan": 0.150, "Credit Card": 0.120}

# Voluntary closures / full prepayments as a % of opening loan count.
CLOSURE = {"Home Loan": 0.011, "LAP": 0.009, "Auto Loan": 0.016,
           "Personal Loan": 0.020, "Credit Card": 0.024}


def build_universe() -> pd.DataFrame:
    """
    One row per loan that exists in either quarter, with the Q1 and Q2
    value of every attribute plus flags saying which population it is in.
    """
    q1 = _q1_tape()

    # ---- write-offs: deeply delinquent Stage 3 loans charged off in Q2 ---
    deep = q1["dpd"] >= 150
    p_wo = np.where(deep, 0.34, 0.0)
    charged_off = RNG.random(len(q1)) < p_wo

    # ---- voluntary closures / full prepayment -------------------------
    close_p = q1["segment"].map(CLOSURE).to_numpy()
    closed = (RNG.random(len(q1)) < close_p) & (~charged_off) & (q1["dpd"] < 30)

    u = q1.copy()
    u["charged_off"] = charged_off
    u["closed"] = closed
    u["in_q1"] = True
    u["in_q2"] = ~(charged_off | closed)
    u["is_new"] = False

    # ---- Q1 attribute blocks ------------------------------------------
    book_cols = ["drawn_balance", "undrawn_limit", "remaining_term_m",
                 "months_on_book", "eir", "cpr_annual"]
    credit_cols = ["dpd", "pd12_pit", "pd12_orig", "watchlist_flag",
                   "impaired_flag"]
    coll_cols = ["lgd_mult"]

    for c in book_cols + credit_cols + coll_cols:
        u[f"q1_{c}"] = u[c]

    # ---- Q2 book: one quarter of amortisation -------------------------
    amort = np.where(u["segment"].isin(["Credit Card"]), 0.995,
                     1.0 - 3.0 / np.maximum(u["q1_remaining_term_m"], 6))
    u["q2_drawn_balance"] = u["q1_drawn_balance"] * amort * \
        np.exp(RNG.normal(0, 0.02, len(u)))
    u["q2_undrawn_limit"] = u["q1_undrawn_limit"] * \
        np.where(u["segment"] == "Credit Card",
                 np.exp(RNG.normal(0.015, 0.05, len(u))), 1.0)
    u["q2_remaining_term_m"] = np.maximum(u["q1_remaining_term_m"] - 3, 3)
    u["q2_months_on_book"] = u["q1_months_on_book"] + 3
    u["q2_eir"] = u["q1_eir"]
    u["q2_cpr_annual"] = u["q1_cpr_annual"]

    # ---- Q2 credit: DPD roll and PD refresh ---------------------------
    roll = RNG.random(len(u))
    dpd1 = u["q1_dpd"].to_numpy()
    seg = u["segment"].to_numpy()
    roll_rate = pd.Series(seg).map(
        {"Home Loan": 0.004, "LAP": 0.007, "Auto Loan": 0.006,
         "Personal Loan": 0.015, "Credit Card": 0.018}).to_numpy()
    cure_rate = 0.45

    dpd2 = dpd1.copy()
    fresh = (dpd1 == 0) & (roll < roll_rate)
    dpd2 = np.where(fresh, RNG.integers(30, 60, len(u)), dpd2)
    worse = (dpd1 > 0) & (roll < 0.30)
    dpd2 = np.where(worse, dpd1 + 90, dpd2)
    cured = (dpd1 > 0) & (dpd1 < 90) & (roll > 1 - cure_rate)
    dpd2 = np.where(cured, 0, dpd2)
    u["q2_dpd"] = np.clip(dpd2, 0, 400).astype(int)

    refresh = pd.Series(seg).map(PD_REFRESH).to_numpy()
    u["q2_pd12_pit"] = np.clip(
        u["q1_pd12_pit"].to_numpy() * refresh * np.exp(RNG.normal(0, 0.12, len(u))),
        0.0008, 0.85)
    u["q2_pd12_orig"] = u["q1_pd12_orig"]
    u["q2_watchlist_flag"] = u["q1_watchlist_flag"] | (RNG.random(len(u)) < 0.010)
    u["q2_impaired_flag"] = u["q1_impaired_flag"]

    # ---- Q2 collateral ------------------------------------------------
    lgd_ref = pd.Series(seg).map(LGD_REFRESH).to_numpy()
    u["q2_lgd_mult"] = np.clip(
        u["q1_lgd_mult"].to_numpy() * lgd_ref * np.exp(RNG.normal(0, 0.03, len(u))),
        0.5, 1.7)

    # ---- new originations in Q2 ---------------------------------------
    new_rows = []
    lid = 900000
    for segment, spec in SEG_SPEC.items():
        n = int(round(spec["n"] * NEW_BUSINESS[segment]))
        bal = np.clip(np.exp(RNG.normal(spec["bal_mu"] + 0.05,
                                        spec["bal_sd"], n)), 0.05, None)
        term = RNG.integers(spec["term"][0], spec["term"][1] + 1, n).astype(float)
        pd_pit = np.clip(spec["pd12"] * 1.10 * np.exp(RNG.normal(0, 0.5, n)),
                         0.0008, 0.75)
        if segment == "Credit Card":
            limit = bal / np.clip(RNG.beta(2.0, 3.2, n), 0.05, 0.95)
            undrawn = np.maximum(limit - bal, 0.0)
        else:
            undrawn = np.zeros(n)
        d = pd.DataFrame({
            "loan_id": [f"N{lid + i}" for i in range(n)],
            "segment": segment,
            "region": RNG.choice(["North", "South", "West", "East"], n,
                                 p=[0.26, 0.26, 0.33, 0.15]),
            "charged_off": False, "closed": False,
            "in_q1": False, "in_q2": True, "is_new": True,
            "vintage_year": 2027,
        })
        for c, v in [("drawn_balance", bal), ("undrawn_limit", undrawn),
                     ("remaining_term_m", term),
                     ("months_on_book", np.full(n, 1.5)),
                     ("eir", spec["eir"] + RNG.normal(0, 0.004, n)),
                     ("cpr_annual", np.full(n, spec["cpr"]))]:
            d[f"q1_{c}"] = v
            d[f"q2_{c}"] = v
        for c, v in [("dpd", np.zeros(n, dtype=int)),
                     ("pd12_pit", pd_pit), ("pd12_orig", pd_pit),
                     ("watchlist_flag", np.zeros(n, dtype=bool)),
                     ("impaired_flag", np.zeros(n, dtype=bool))]:
            d[f"q1_{c}"] = v
            d[f"q2_{c}"] = v
        lm = np.clip(RNG.normal(1.0, 0.12, n), 0.55, 1.5)
        d["q1_lgd_mult"] = lm
        d["q2_lgd_mult"] = lm
        new_rows.append(d)
        lid += n

    keep = ["loan_id", "segment", "region", "vintage_year", "charged_off",
            "closed", "in_q1", "in_q2", "is_new"] + \
           [f"q{q}_{c}" for q in (1, 2)
            for c in book_cols + credit_cols + coll_cols]
    universe = pd.concat([u[keep]] + [d[keep] for d in new_rows],
                         ignore_index=True)
    return universe


# ----------------------------------------------------------------------
# Tape assembly under a set of driver switches
# ----------------------------------------------------------------------

BOOK_COLS = ["drawn_balance", "undrawn_limit", "remaining_term_m",
             "months_on_book", "eir", "cpr_annual"]
CREDIT_COLS = ["dpd", "pd12_pit", "pd12_orig", "watchlist_flag",
               "impaired_flag"]
COLL_COLS = ["lgd_mult"]


def make_tape(universe: pd.DataFrame, *, writeoff: bool, book: bool,
              credit: bool, collateral: bool) -> pd.DataFrame:
    """
    Build the loan tape implied by a subset of driver switches.

      writeoff   True -> loans charged off in Q2 are removed
      book       True -> Q2 population (closures out, new business in)
                         and Q2 balances / terms / seasoning
      credit     True -> Q2 DPD, point-in-time PD, watchlist flags
      collateral True -> Q2 loan-level LGD multipliers

    New loans exist only when `book` is on. Loans that left the book keep
    their Q1 attributes when `book` is off, which is what makes the
    switches independent of one another.
    """
    df = universe
    mask = df["in_q1"].to_numpy().copy()
    if book:
        mask = df["in_q2"].to_numpy().copy()
    elif writeoff:
        mask = mask & ~df["charged_off"].to_numpy()
    if book and not writeoff:
        # book movement without the write-off step: put the charged-off
        # loans back so the two switches do not overlap
        mask = mask | (df["in_q1"].to_numpy() & df["charged_off"].to_numpy())

    t = df.loc[mask, ["loan_id", "segment", "region", "vintage_year"]].copy()
    src_book = "q2" if book else "q1"
    src_credit = "q2" if credit else "q1"
    src_coll = "q2" if collateral else "q1"
    for c in BOOK_COLS:
        t[c] = df.loc[mask, f"{src_book}_{c}"].to_numpy()
    for c in CREDIT_COLS:
        t[c] = df.loc[mask, f"{src_credit}_{c}"].to_numpy()
    for c in COLL_COLS:
        t[c] = df.loc[mask, f"{src_coll}_{c}"].to_numpy()
    return t.reset_index(drop=True)


# ----------------------------------------------------------------------
# Macro, model and overlay states
# ----------------------------------------------------------------------

def macro_q1() -> MacroSet:
    return MacroSet(
        paths={
            "Upside":   MacroPath("Upside",
                                  np.array([6.8, 6.5, 6.6]),
                                  np.array([7.4, 7.2, 6.9]),
                                  np.array([7.5, 7.0, 6.2])),
            "Base":     MacroPath("Base",
                                  np.array([7.4, 7.3, 7.3]),
                                  np.array([6.5, 6.6, 6.5]),
                                  np.array([5.0, 5.0, 5.0])),
            "Downside": MacroPath("Downside",
                                  np.array([8.9, 9.4, 8.6]),
                                  np.array([4.1, 3.6, 5.0]),
                                  np.array([0.5, -1.5, 1.0])),
        },
        weights={"Upside": 0.20, "Base": 0.55, "Downside": 0.25})


def macro_q2() -> MacroSet:
    """Downside path deepens and its weight goes up: 25% -> 28%."""
    return MacroSet(
        paths={
            "Upside":   MacroPath("Upside",
                                  np.array([6.9, 6.6, 6.6]),
                                  np.array([7.2, 7.0, 6.8]),
                                  np.array([7.1, 6.7, 6.0])),
            "Base":     MacroPath("Base",
                                  np.array([7.45, 7.35, 7.3]),
                                  np.array([6.35, 6.45, 6.5]),
                                  np.array([4.7, 4.85, 4.95])),
            "Downside": MacroPath("Downside",
                                  np.array([9.0, 9.55, 8.7]),
                                  np.array([3.95, 3.45, 4.9]),
                                  np.array([0.1, -1.9, 0.9])),
        },
        weights={"Upside": 0.175, "Base": 0.545, "Downside": 0.28})


def model_q1() -> ModelParams:
    return ModelParams(
        lgd_base={"Home Loan": 0.18, "LAP": 0.28, "Auto Loan": 0.42,
                  "Personal Loan": 0.72, "Credit Card": 0.78},
        ccf={"Credit Card": 0.45},
        beta_unemp={"Home Loan": 0.24, "LAP": 0.28, "Auto Loan": 0.30,
                    "Personal Loan": 0.38, "Credit Card": 0.42},
        beta_gdp={"Home Loan": 0.07, "LAP": 0.09, "Auto Loan": 0.10,
                  "Personal Loan": 0.13, "Credit Card": 0.14},
        beta_hpi={"Home Loan": 0.020, "LAP": 0.026, "Auto Loan": 0.008,
                  "Personal Loan": 0.0, "Credit Card": 0.0},
        recovery_lag_months={"Home Loan": 30, "LAP": 26, "Auto Loan": 12,
                             "Personal Loan": 15, "Credit Card": 10})


def model_q2() -> ModelParams:
    """
    Q2 recalibration signed off by the model risk committee:

      * Personal Loan LGD cut 72% -> 68% on three more years of recovery data
      * Credit Card CCF raised 45% -> 52% after a drawdown study on
        pre-default utilisation
      * Home Loan LGD raised 18% -> 19% on a longer realisation timeline

    Two of the three push the reserve up, one pushes it down, which is
    what a real recalibration usually looks like.
    """
    p = model_q1()
    lgd = dict(p.lgd_base)
    lgd["Personal Loan"] = 0.68
    lgd["Home Loan"] = 0.19
    return ModelParams(
        lgd_base=lgd,
        ccf={"Credit Card": 0.52},
        beta_unemp=p.beta_unemp, beta_gdp=p.beta_gdp, beta_hpi=p.beta_hpi,
        recovery_lag_months=p.recovery_lag_months)


def overlay_q1() -> OverlayParams:
    return OverlayParams(
        rates={"Personal Loan": 0.070, "Credit Card": 0.070,
               "LAP": 0.030, "Home Loan": 0.0, "Auto Loan": 0.0},
        note="Unsecured sector overlay (7%) for post-2025 fintech-sourced "
             "vintages not yet in the PD calibration window; LAP overlay "
             "(3%) for a data-quality gap in collateral revaluation dates.")


def overlay_q2() -> OverlayParams:
    return OverlayParams(
        rates={"Personal Loan": 0.105, "Credit Card": 0.105,
               "LAP": 0.0, "Home Loan": 0.0, "Auto Loan": 0.0},
        note="Unsecured overlay raised 7% -> 10.5% on rising early-vintage "
             "delinquency not yet captured by the model; LAP data-quality "
             "overlay released after the collateral revaluation backlog "
             "was cleared.")
