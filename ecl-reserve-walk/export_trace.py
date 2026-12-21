"""
export_trace.py
===============
Picks a handful of loans and exports everything needed to rebuild their
ECL from first principles in Excel, so the workbook can prove the engine
rather than just quote it. One loan per segment, chosen to cover Stage 1,
Stage 2 and Stage 3.
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

from ecl_engine import compute_ecl, assign_stage, seasoning_curve
import build_portfolio as bp

OUT = Path(__file__).parent / "output"

FIELDS = ["loan_id", "segment", "region", "drawn_balance", "undrawn_limit",
          "remaining_term_m", "months_on_book", "eir", "cpr_annual",
          "pd12_pit", "pd12_orig", "dpd", "lgd_mult", "watchlist_flag"]


def main() -> None:
    universe = bp.build_universe()
    t1 = bp.make_tape(universe, writeoff=False, book=False,
                      credit=False, collateral=False)
    t2 = bp.make_tape(universe, writeoff=True, book=True,
                      credit=True, collateral=True)
    e1 = compute_ecl(t1, bp.macro_q1(), bp.model_q1(), bp.overlay_q1())
    e2 = compute_ecl(t2, bp.macro_q2(), bp.model_q2(), bp.overlay_q2())

    t2 = t2.assign(stage=e2["stage"].to_numpy(),
                   ecl_total=e2["ecl_total"].to_numpy(),
                   ecl_modelled=e2["ecl_modelled"].to_numpy(),
                   overlay=e2["overlay"].to_numpy(),
                   ecl_upside=e2["ecl_upside"].to_numpy(),
                   ecl_base=e2["ecl_base"].to_numpy(),
                   ecl_downside=e2["ecl_downside"].to_numpy(),
                   ead=e2["ead"].to_numpy())
    s1 = e1.set_index("loan_id")["stage"]

    picks = []
    wanted = [("Home Loan", 1), ("Personal Loan", 2), ("Credit Card", 2),
              ("LAP", 3), ("Auto Loan", 1)]
    for seg, stage in wanted:
        c = t2[(t2.segment == seg) & (t2.stage == stage) &
               (t2.loan_id.isin(s1.index)) &
               (t2.drawn_balance > t2[t2.segment == seg].drawn_balance.median())]
        picks.append(c.sort_values("ecl_total", ascending=False).iloc[[0]])
    trace = pd.concat(picks, ignore_index=True)
    trace["stage_q1"] = s1.loc[trace.loan_id].to_numpy()
    trace["ecl_q1"] = e1.set_index("loan_id").loc[trace.loan_id,
                                                  "ecl_total"].to_numpy()
    # months on book at the start of the projection, and the seasoning
    # normaliser the engine uses
    trace["season_norm"] = seasoning_curve(
        trace["months_on_book"].to_numpy() + 6.0)
    trace.to_csv(OUT / "trace_loans.csv", index=False)
    print(trace[["loan_id", "segment", "stage", "stage_q1", "drawn_balance",
                 "ecl_total"]].to_string(index=False))

    # macro scalars actually used, so Excel can reproduce them
    rows = []
    for qtr, ms, mp in (("2027Q1", bp.macro_q1(), bp.model_q1()),
                        ("2027Q2", bp.macro_q2(), bp.model_q2())):
        from ecl_engine import hazard_scalars, lgd_scalars
        for seg in bp.SEG_SPEC:
            hz = hazard_scalars(ms, mp, seg, 10)
            lz = lgd_scalars(ms, mp, seg, 10)
            for scen in ms.paths:
                for y in range(3):
                    rows.append({"reporting_qtr": qtr, "segment": seg,
                                 "scenario": scen, "year": 2027 + y,
                                 "hazard_scalar": hz[scen][y],
                                 "lgd_scalar": lz[scen][y],
                                 "weight": ms.weights[scen]})
    pd.DataFrame(rows).to_csv(OUT / "macro_scalars.csv", index=False)
    print("scalars written")


if __name__ == "__main__":
    main()
