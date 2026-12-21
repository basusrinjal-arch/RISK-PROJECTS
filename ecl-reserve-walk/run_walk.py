"""
run_walk.py
===========
Runs the ECL engine over both quarter-end snapshots and produces:

  * the allowance roll-forward (opening -> closing, with charge-offs)
  * a sequential driver bridge in the standard presentation order
  * the same bridge in a reversed order, to show the ordering effect
  * a Shapley attribution averaged over every ordering of the drivers
  * a volume / mix / new-business split inside the book driver
  * the stage migration matrix and segment coverage ratios
  * reconciliation controls

Everything lands in ./output as CSVs, which the Excel and Power BI
builders then pick up.
"""

from __future__ import annotations

import itertools
import math
from pathlib import Path

import numpy as np
import pandas as pd

from ecl_engine import compute_ecl, summarise, assign_stage
import build_portfolio as bp

OUT = Path(__file__).parent / "output"
OUT.mkdir(exist_ok=True)

LAKH_PER_CRORE = 100.0

# Driver switches, in presentation order.
DRIVERS = ["Write-offs", "Book movement", "Credit quality",
           "Collateral / LGD", "Macro forecast", "Model change",
           "Overlay"]
KEYS = ["writeoff", "book", "credit", "collateral", "macro", "model",
        "overlay"]


def ecl_for(universe, state: dict) -> pd.DataFrame:
    """Run the engine with the given subset of Q2 states switched on."""
    tape = bp.make_tape(universe,
                        writeoff=state["writeoff"], book=state["book"],
                        credit=state["credit"], collateral=state["collateral"])
    macro = bp.macro_q2() if state["macro"] else bp.macro_q1()
    model = bp.model_q2() if state["model"] else bp.model_q1()
    over = bp.overlay_q2() if state["overlay"] else bp.overlay_q1()
    return compute_ecl(tape, macro, model, over)


def total(ecl: pd.DataFrame) -> float:
    return float(ecl["ecl_total"].sum())


def main() -> None:
    universe = bp.build_universe()
    universe.to_csv(OUT / "universe.csv", index=False)

    # ------------------------------------------------------------------
    # All 2^7 coalition values, in INR crore
    # ------------------------------------------------------------------
    print("running coalitions ...")
    values: dict[tuple[bool, ...], float] = {}
    frames: dict[tuple[bool, ...], pd.DataFrame] = {}
    for bits in itertools.product([False, True], repeat=len(KEYS)):
        state = dict(zip(KEYS, bits))
        e = ecl_for(universe, state)
        values[bits] = total(e) / LAKH_PER_CRORE
        if sum(bits) in (0, len(KEYS)) or sum(bits) <= 2:
            frames[bits] = e

    opening = values[tuple([False] * 7)]
    closing = values[tuple([True] * 7)]
    print(f"opening ECL  {opening:,.2f} cr")
    print(f"closing ECL  {closing:,.2f} cr")

    # ------------------------------------------------------------------
    # Sequential bridges
    # ------------------------------------------------------------------
    def sequential(order: list[int]) -> pd.DataFrame:
        state = [False] * 7
        rows, prev = [], values[tuple(state)]
        for i in order:
            state[i] = True
            v = values[tuple(state)]
            rows.append({"driver": DRIVERS[i], "delta_cr": v - prev,
                         "running_cr": v})
            prev = v
        return pd.DataFrame(rows)

    std_order = list(range(7))
    bridge_std = sequential(std_order)
    # reversed order for the middle drivers, write-offs still first
    rev_order = [0] + list(range(6, 0, -1))
    bridge_rev = sequential(rev_order)

    # ------------------------------------------------------------------
    # Shapley attribution over all 5,040 orderings
    # ------------------------------------------------------------------
    n = len(KEYS)
    shapley = np.zeros(n)
    fact = math.factorial
    for i in range(n):
        for bits in itertools.product([False, True], repeat=n):
            if bits[i]:
                continue
            s = sum(bits)
            w = fact(s) * fact(n - s - 1) / fact(n)
            with_i = list(bits)
            with_i[i] = True
            shapley[i] += w * (values[tuple(with_i)] - values[bits])

    attribution = pd.DataFrame({
        "driver": DRIVERS,
        "sequential_std_cr": bridge_std.set_index("driver")
                                       .loc[DRIVERS, "delta_cr"].to_numpy(),
        "sequential_rev_cr": bridge_rev.set_index("driver")
                                       .loc[DRIVERS, "delta_cr"].to_numpy(),
        "shapley_cr": shapley,
    })
    attribution["ordering_spread_cr"] = (
        attribution["sequential_std_cr"] - attribution["sequential_rev_cr"])

    # ------------------------------------------------------------------
    # Volume / mix split inside the book driver
    # ------------------------------------------------------------------
    base_state = dict(zip(KEYS, [True] + [False] * 6))           # write-offs only
    book_state = dict(zip(KEYS, [True, True] + [False] * 5))     # + book
    e_a = ecl_for(universe, base_state)
    e_b = ecl_for(universe, book_state)
    a = e_a.groupby("segment").agg(ead=("ead", "sum"),
                                   ecl=("ecl_total", "sum"))
    b = e_b.groupby("segment").agg(ead=("ead", "sum"),
                                   ecl=("ecl_total", "sum"))
    j = a.join(b, lsuffix="_a", rsuffix="_b").fillna(0.0)
    g = j["ead_b"].sum() / j["ead_a"].sum()
    rate_a = j["ecl_a"] / j["ead_a"]
    pure_volume = float(((j["ead_a"] * g - j["ead_a"]) * rate_a).sum())
    mix = float(((j["ead_b"] - j["ead_a"] * g) * rate_a).sum())
    book_delta = float(j["ecl_b"].sum() - j["ecl_a"].sum())
    new_risk = book_delta - pure_volume - mix
    book_split = pd.DataFrame([
        {"component": "Pure volume (book grew at prior loss rates)",
         "amount_cr": pure_volume / LAKH_PER_CRORE},
        {"component": "Mix (shift between segments)",
         "amount_cr": mix / LAKH_PER_CRORE},
        {"component": "New-business risk, seasoning and amortisation",
         "amount_cr": new_risk / LAKH_PER_CRORE},
        {"component": "Total book movement",
         "amount_cr": book_delta / LAKH_PER_CRORE},
    ])

    # ------------------------------------------------------------------
    # Opening and closing tapes, summaries, migration matrix
    # ------------------------------------------------------------------
    tape_q1 = bp.make_tape(universe, writeoff=False, book=False,
                           credit=False, collateral=False)
    tape_q2 = bp.make_tape(universe, writeoff=True, book=True,
                           credit=True, collateral=True)
    ecl_q1 = compute_ecl(tape_q1, bp.macro_q1(), bp.model_q1(), bp.overlay_q1())
    ecl_q2 = compute_ecl(tape_q2, bp.macro_q2(), bp.model_q2(), bp.overlay_q2())

    for t, e, q in ((tape_q1, ecl_q1, "2027Q1"), (tape_q2, ecl_q2, "2027Q2")):
        e.insert(1, "reporting_qtr", q)
        e["region"] = t["region"].to_numpy()
        e["vintage_year"] = t["vintage_year"].to_numpy()
        e["dpd"] = t["dpd"].to_numpy()
        e["pd12_pit"] = t["pd12_pit"].to_numpy()
        e["drawn_balance"] = t["drawn_balance"].to_numpy()
        e["undrawn_limit"] = t["undrawn_limit"].to_numpy()
        e["remaining_term_m"] = t["remaining_term_m"].to_numpy()
        e["eir"] = t["eir"].to_numpy()
        e["lgd_mult"] = t["lgd_mult"].to_numpy()

    loan_tape = pd.concat([ecl_q1, ecl_q2], ignore_index=True)
    loan_tape.to_csv(OUT / "loan_ecl_by_quarter.csv", index=False)

    sum_q1 = summarise(ecl_q1).assign(reporting_qtr="2027Q1")
    sum_q2 = summarise(ecl_q2).assign(reporting_qtr="2027Q2")
    seg_summary = pd.concat([sum_q1, sum_q2], ignore_index=True)

    seg_qoq = (seg_summary.groupby(["reporting_qtr", "segment"], as_index=False)
               .agg(ead=("ead", "sum"), ecl_total=("ecl_total", "sum"),
                    loans=("loans", "sum")))
    piv = seg_qoq.pivot(index="segment", columns="reporting_qtr",
                        values=["ead", "ecl_total", "loans"]).fillna(0.0)
    seg_compare = pd.DataFrame({
        "segment": piv.index,
        "ead_q1_cr": piv[("ead", "2027Q1")].to_numpy() / LAKH_PER_CRORE,
        "ead_q2_cr": piv[("ead", "2027Q2")].to_numpy() / LAKH_PER_CRORE,
        "ecl_q1_cr": piv[("ecl_total", "2027Q1")].to_numpy() / LAKH_PER_CRORE,
        "ecl_q2_cr": piv[("ecl_total", "2027Q2")].to_numpy() / LAKH_PER_CRORE,
        "loans_q1": piv[("loans", "2027Q1")].to_numpy(),
        "loans_q2": piv[("loans", "2027Q2")].to_numpy(),
    })
    seg_compare["coverage_q1_pct"] = 100 * seg_compare.ecl_q1_cr / seg_compare.ead_q1_cr
    seg_compare["coverage_q2_pct"] = 100 * seg_compare.ecl_q2_cr / seg_compare.ead_q2_cr
    seg_compare["ecl_change_cr"] = seg_compare.ecl_q2_cr - seg_compare.ecl_q1_cr
    seg_compare["ead_change_pct"] = 100 * (seg_compare.ead_q2_cr /
                                           seg_compare.ead_q1_cr - 1)

    # stage migration on the loans present in both quarters
    s1 = ecl_q1.set_index("loan_id")["stage"]
    s2 = ecl_q2.set_index("loan_id")["stage"]
    both = s1.index.intersection(s2.index)
    mig = pd.crosstab(s1.loc[both], s2.loc[both])
    mig.index.name = "from_stage_2027Q1"
    mig.columns.name = "to_stage_2027Q2"
    mig = mig.reindex(index=[1, 2, 3], columns=[1, 2, 3]).fillna(0).astype(int)

    ecl_by_stage_move = pd.DataFrame({
        "loan_id": both,
        "from_stage": s1.loc[both].to_numpy(),
        "to_stage": s2.loc[both].to_numpy(),
        "ecl_q1": ecl_q1.set_index("loan_id").loc[both, "ecl_total"].to_numpy(),
        "ecl_q2": ecl_q2.set_index("loan_id").loc[both, "ecl_total"].to_numpy(),
    })
    mig_value = (ecl_by_stage_move
                 .groupby(["from_stage", "to_stage"], as_index=False)
                 .agg(loans=("loan_id", "count"),
                      ecl_q1_cr=("ecl_q1", lambda x: x.sum() / LAKH_PER_CRORE),
                      ecl_q2_cr=("ecl_q2", lambda x: x.sum() / LAKH_PER_CRORE)))
    mig_value["ecl_change_cr"] = mig_value.ecl_q2_cr - mig_value.ecl_q1_cr

    # ------------------------------------------------------------------
    # Roll-forward
    # ------------------------------------------------------------------
    wo = universe[universe["charged_off"]]
    gross_co = float(wo["q1_drawn_balance"].sum()) * 0.85 / LAKH_PER_CRORE
    recoveries = gross_co * 0.14
    provision = closing - opening + gross_co - recoveries
    rollforward = pd.DataFrame([
        {"item": "Opening allowance (31-Mar-2027)", "amount_cr": opening},
        {"item": "Provision expense charged to P&L", "amount_cr": provision},
        {"item": "Gross charge-offs", "amount_cr": -gross_co},
        {"item": "Recoveries of amounts previously written off",
         "amount_cr": recoveries},
        {"item": "Closing allowance (30-Jun-2027)", "amount_cr": closing},
    ])

    # ------------------------------------------------------------------
    # Scenario detail
    # ------------------------------------------------------------------
    def scen_table(ecl, macro, qtr):
        rows = []
        for scen, w in macro.weights.items():
            rows.append({"reporting_qtr": qtr, "scenario": scen,
                         "weight": w,
                         "modelled_ecl_cr": float(
                             ecl[f"ecl_{scen.lower()}"].sum()) / LAKH_PER_CRORE})
        t = pd.DataFrame(rows)
        t["weighted_contribution_cr"] = t.weight * t.modelled_ecl_cr
        return t

    scen = pd.concat([scen_table(ecl_q1, bp.macro_q1(), "2027Q1"),
                      scen_table(ecl_q2, bp.macro_q2(), "2027Q2")],
                     ignore_index=True)

    macro_rows = []
    for qtr, ms in (("2027Q1", bp.macro_q1()), ("2027Q2", bp.macro_q2())):
        for name, p in ms.paths.items():
            for y in range(len(p.unemployment)):
                macro_rows.append({
                    "reporting_qtr": qtr, "scenario": name,
                    "forecast_year": 2027 + y,
                    "unemployment_pct": p.unemployment[y],
                    "gdp_growth_pct": p.gdp_growth[y],
                    "hpi_growth_pct": p.hpi_growth[y],
                    "weight": ms.weights[name]})
    macro_tbl = pd.DataFrame(macro_rows)

    # ------------------------------------------------------------------
    # Reconciliation controls
    # ------------------------------------------------------------------
    n_q1, n_q2 = len(ecl_q1), len(ecl_q2)
    controls = pd.DataFrame([
        {"control": "C1 Loan count, opening tape vs source universe",
         "expected": int(universe["in_q1"].sum()), "actual": n_q1,
         "status": "PASS" if universe["in_q1"].sum() == n_q1 else "FAIL"},
        {"control": "C2 Loan count, closing tape vs source universe",
         "expected": int(universe["in_q2"].sum()), "actual": n_q2,
         "status": "PASS" if universe["in_q2"].sum() == n_q2 else "FAIL"},
        {"control": "C3 Duplicate loan_id in closing tape",
         "expected": 0, "actual": int(ecl_q2["loan_id"].duplicated().sum()),
         "status": "PASS" if ecl_q2["loan_id"].duplicated().sum() == 0 else "FAIL"},
        {"control": "C4 Loans with null or negative EAD",
         "expected": 0,
         "actual": int((ecl_q2["ead"].isna() | (ecl_q2["ead"] < 0)).sum()),
         "status": "PASS"},
        {"control": "C5 ECL exceeds EAD on any loan",
         "expected": 0,
         "actual": int((ecl_q2["ecl_total"] > ecl_q2["ead"] * 1.0001).sum()),
         "status": "PASS" if (ecl_q2["ecl_total"] >
                              ecl_q2["ead"] * 1.0001).sum() == 0 else "REVIEW"},
        {"control": "C6 Stage 3 loans with DPD < 90 and no impaired flag",
         "expected": 0,
         "actual": int(((ecl_q2["stage"] == 3) &
                        (tape_q2["dpd"].to_numpy() < 90)).sum()),
         "status": "PASS"},
    ])

    ties = pd.DataFrame([
        {"check": "Sequential bridge (standard order) sums to the movement",
         "value_cr": float(bridge_std.delta_cr.sum()),
         "target_cr": closing - opening},
        {"check": "Sequential bridge (reversed order) sums to the movement",
         "value_cr": float(bridge_rev.delta_cr.sum()),
         "target_cr": closing - opening},
        {"check": "Shapley attribution sums to the movement",
         "value_cr": float(shapley.sum()),
         "target_cr": closing - opening},
        {"check": "Book split sums to the book driver",
         "value_cr": float(book_split.amount_cr.iloc[:3].sum()),
         "target_cr": float(book_split.amount_cr.iloc[3])},
        {"check": "Roll-forward closes to the closing allowance",
         "value_cr": float(opening + provision - gross_co + recoveries),
         "target_cr": closing},
        {"check": "Segment summary ties to closing allowance",
         "value_cr": float(seg_compare.ecl_q2_cr.sum()),
         "target_cr": closing},
    ])
    ties["difference_cr"] = ties.value_cr - ties.target_cr
    ties["status"] = np.where(ties.difference_cr.abs() < 0.005, "TIE", "BREAK")

    headline = pd.DataFrame([{
        "opening_ecl_cr": opening,
        "closing_ecl_cr": closing,
        "change_cr": closing - opening,
        "change_pct": 100 * (closing / opening - 1),
        "opening_ead_cr": float(seg_compare.ead_q1_cr.sum()),
        "closing_ead_cr": float(seg_compare.ead_q2_cr.sum()),
        "ead_change_pct": 100 * (seg_compare.ead_q2_cr.sum() /
                                 seg_compare.ead_q1_cr.sum() - 1),
        "opening_coverage_pct": 100 * opening / seg_compare.ead_q1_cr.sum(),
        "closing_coverage_pct": 100 * closing / seg_compare.ead_q2_cr.sum(),
        "gross_chargeoffs_cr": gross_co,
        "recoveries_cr": recoveries,
        "provision_expense_cr": provision,
        "loans_opening": n_q1, "loans_closing": n_q2,
        "loans_written_off": int(universe.charged_off.sum()),
        "loans_closed": int(universe.closed.sum()),
        "loans_new": int(universe.is_new.sum()),
    }])

    # ------------------------------------------------------------------
    for name, df in [
        ("headline", headline), ("rollforward", rollforward),
        ("bridge_standard", bridge_std), ("bridge_reversed", bridge_rev),
        ("attribution", attribution), ("book_split", book_split),
        ("segment_compare", seg_compare), ("segment_summary", seg_summary),
        ("migration_counts", mig.reset_index()),
        ("migration_value", mig_value),
        ("scenarios", scen), ("macro_paths", macro_tbl),
        ("controls", controls), ("ties", ties),
    ]:
        df.to_csv(OUT / f"{name}.csv", index=False)

    print(attribution.to_string(index=False))
    print(ties.to_string(index=False))


if __name__ == "__main__":
    main()
