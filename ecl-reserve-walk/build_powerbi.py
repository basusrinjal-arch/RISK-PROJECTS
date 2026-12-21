"""
build_powerbi.py
================
Writes a Power BI-ready star schema from the engine output: one fact table
at loan x quarter grain, one fact table for the driver bridge, and four
dimensions. Plus the DAX measures as a text file to paste in.
"""
from __future__ import annotations

from pathlib import Path

import pandas as pd

OUT = Path(__file__).parent / "output"
PBI = OUT / "powerbi"
PBI.mkdir(exist_ok=True)

QDATE = {"2027Q1": "2027-03-31", "2027Q2": "2027-06-30"}


def main() -> None:
    loans = pd.read_csv(OUT / "loan_ecl_by_quarter.csv")
    bridge = pd.read_csv(OUT / "bridge_standard.csv")
    attrib = pd.read_csv(OUT / "attribution.csv")
    scen = pd.read_csv(OUT / "scenarios.csv")

    seg_keys = {s: i + 1 for i, s in enumerate(sorted(loans.segment.unique()))}

    fact = pd.DataFrame({
        "loan_id": loans.loan_id,
        "date_key": loans.reporting_qtr.map(QDATE),
        "reporting_qtr": loans.reporting_qtr,
        "segment_key": loans.segment.map(seg_keys),
        "region": loans.region,
        "stage": loans.stage,
        "vintage_year": loans.vintage_year,
        "dpd": loans.dpd,
        "dpd_bucket": pd.cut(loans.dpd, [-1, 0, 29, 59, 89, 10**6],
                             labels=["Current", "1-29", "30-59", "60-89",
                                     "90+"]),
        "pd12_pit": loans.pd12_pit.round(6),
        "drawn_balance_lakh": loans.drawn_balance.round(4),
        "ead_lakh": loans.ead.round(4),
        "ecl_modelled_lakh": loans.ecl_modelled.round(6),
        "overlay_lakh": loans.overlay.round(6),
        "ecl_total_lakh": loans.ecl_total.round(6),
        "ecl_upside_lakh": loans.ecl_upside.round(6),
        "ecl_base_lakh": loans.ecl_base.round(6),
        "ecl_downside_lakh": loans.ecl_downside.round(6),
    })
    for c in ("ead", "ecl_modelled", "overlay", "ecl_total"):
        fact[f"{c}_cr"] = (fact[f"{c}_lakh"] / 100.0).round(8)
    fact.to_csv(PBI / "fact_loan_ecl.csv", index=False)

    fb = bridge.copy()
    fb.insert(0, "step", range(1, len(fb) + 1))
    fb["date_key"] = QDATE["2027Q2"]
    fb["reporting_qtr"] = "2027Q2"
    fb = fb.rename(columns={"delta_cr": "movement_cr",
                            "running_cr": "running_total_cr"})
    fb = fb.merge(attrib[["driver", "sequential_rev_cr", "shapley_cr"]],
                  on="driver", how="left")
    fb["direction"] = fb.movement_cr.apply(lambda x: "Increase" if x > 0
                                           else "Decrease")
    fb.to_csv(PBI / "fact_driver_bridge.csv", index=False)

    pd.DataFrame([
        {"date_key": "2027-03-31", "year": 2027, "quarter": "2027Q1",
         "quarter_number": 1, "quarter_end": True, "month_name": "Mar"},
        {"date_key": "2027-06-30", "year": 2027, "quarter": "2027Q2",
         "quarter_number": 2, "quarter_end": True, "month_name": "Jun"},
    ]).to_csv(PBI / "dim_date.csv", index=False)

    pd.DataFrame([
        {"segment_key": seg_keys["Home Loan"], "segment": "Home Loan",
         "secured": "Secured", "product_family": "Mortgage",
         "sort_order": 1},
        {"segment_key": seg_keys["LAP"], "segment": "LAP",
         "secured": "Secured", "product_family": "Mortgage",
         "sort_order": 2},
        {"segment_key": seg_keys["Auto Loan"], "segment": "Auto Loan",
         "secured": "Secured", "product_family": "Vehicle", "sort_order": 3},
        {"segment_key": seg_keys["Personal Loan"], "segment": "Personal Loan",
         "secured": "Unsecured", "product_family": "Personal",
         "sort_order": 4},
        {"segment_key": seg_keys["Credit Card"], "segment": "Credit Card",
         "secured": "Unsecured", "product_family": "Revolving",
         "sort_order": 5},
    ]).to_csv(PBI / "dim_segment.csv", index=False)

    pd.DataFrame([
        {"stage": 1, "stage_label": "Stage 1 - performing",
         "ecl_basis": "12-month ECL",
         "definition": "No significant increase in credit risk since "
                       "origination"},
        {"stage": 2, "stage_label": "Stage 2 - significant increase",
         "ecl_basis": "Lifetime ECL",
         "definition": "30+ DPD backstop, relative PD trigger or watchlist"},
        {"stage": 3, "stage_label": "Stage 3 - credit impaired",
         "ecl_basis": "Lifetime ECL",
         "definition": "90+ DPD or unlikely to pay"},
    ]).to_csv(PBI / "dim_stage.csv", index=False)

    ds = scen.rename(columns={"reporting_qtr": "quarter"})
    ds["date_key"] = ds.quarter.map(QDATE)
    ds.to_csv(PBI / "dim_scenario.csv", index=False)

    (PBI / "dax_measures.txt").write_text(DAX)
    print("power bi files written to", PBI)
    for f in sorted(PBI.iterdir()):
        print(" ", f.name, f"{f.stat().st_size/1024:,.0f} KB")


DAX = """\
-- ECL Reserve Walk dashboard - DAX measures
-- Paste each into Power BI Desktop as a new measure on fact_loan_ecl,
-- except the bridge measures, which belong on fact_driver_bridge.
-- dim_date must be marked as a date table (Table tools > Mark as date
-- table > date_key) before any time intelligence will work.

Total ECL =
SUM ( fact_loan_ecl[ecl_total_cr] )

Total EAD =
SUM ( fact_loan_ecl[ead_cr] )

Modelled ECL =
SUM ( fact_loan_ecl[ecl_modelled_cr] )

Overlay =
SUM ( fact_loan_ecl[overlay_cr] )

Overlay share =
DIVIDE ( [Overlay], [Total ECL] )

Coverage % =
DIVIDE ( [Total ECL], [Total EAD] )

Loan count =
DISTINCTCOUNT ( fact_loan_ecl[loan_id] )

ECL PQ =
CALCULATE ( [Total ECL], PREVIOUSQUARTER ( dim_date[date_key] ) )

ECL QoQ =
[Total ECL] - [ECL PQ]

ECL QoQ % =
DIVIDE ( [ECL QoQ], [ECL PQ] )

EAD PQ =
CALCULATE ( [Total EAD], PREVIOUSQUARTER ( dim_date[date_key] ) )

EAD QoQ % =
DIVIDE ( [Total EAD] - [EAD PQ], [EAD PQ] )

Coverage PQ =
CALCULATE ( [Coverage %], PREVIOUSQUARTER ( dim_date[date_key] ) )

Coverage change bps =
( [Coverage %] - [Coverage PQ] ) * 10000

Stage 2+3 ECL =
CALCULATE ( [Total ECL], fact_loan_ecl[stage] IN { 2, 3 } )

Stage 2+3 share of ECL =
DIVIDE ( [Stage 2+3 ECL], [Total ECL] )

Stage 2+3 EAD =
CALCULATE ( [Total EAD], fact_loan_ecl[stage] IN { 2, 3 } )

Stage 2+3 share of EAD =
DIVIDE ( [Stage 2+3 EAD], [Total EAD] )

Downside multiple =
DIVIDE (
    SUM ( fact_loan_ecl[ecl_downside_lakh] ),
    SUM ( fact_loan_ecl[ecl_base_lakh] )
)

-- fact_driver_bridge -----------------------------------------------

Bridge movement =
SUM ( fact_driver_bridge[movement_cr] )

Bridge running total =
CALCULATE (
    [Bridge movement],
    FILTER (
        ALLSELECTED ( fact_driver_bridge ),
        fact_driver_bridge[step] <= MAX ( fact_driver_bridge[step] )
    )
)

Shapley movement =
SUM ( fact_driver_bridge[shapley_cr] )

Ordering spread =
[Bridge movement] - SUM ( fact_driver_bridge[sequential_rev_cr] )

Ordering spread % =
DIVIDE ( [Ordering spread], [Shapley movement] )

-- Notes ---------------------------------------------------------------
-- Measure vs calculated column, if you are asked:
--   [Total ECL] is a measure. It is evaluated at query time, in whatever
--   filter context the slicers and the visual create, so one definition
--   serves every level of every hierarchy.
--   fact_loan_ecl[dpd_bucket] is a calculated column. It is evaluated
--   row by row at refresh, stored in the model, and cannot respond to a
--   slicer. Use columns for things you slice BY, measures for things you
--   aggregate.
"""


if __name__ == "__main__":
    main()
