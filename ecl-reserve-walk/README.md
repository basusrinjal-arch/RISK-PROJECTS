# ECL Reserve Walk & Lineage Pack

An IFRS 9 / Ind AS 109 expected-credit-loss engine, a quarter-on-quarter
reserve walk with driver attribution, and the data lineage behind both.
Built as proof of work for a credit modelling / credit reserves role.

**Headline:** on a ₹2,015 cr retail loan book, the allowance moved from
₹19.64 cr to ₹23.73 cr — up 20.9% on exposure growth of 1.9%. Credit
quality contributed ₹2.91 cr and the macro forecast ₹1.37 cr; volume
contributed nothing.

---

## What is here

| File | What it is |
|---|---|
| `ECL_Reserve_Walk_and_Lineage_Pack.xlsx` | The deliverable. Twelve tabs, 2,192 live formulas, zero errors. |
| `ecl_engine.py` | The model: hazard-based PD term structure, macro satellite scalars, IFRS 9 staging, EIR discounting, scenario weighting, overlays. |
| `build_portfolio.py` | Two quarter-end snapshots of a 14,400-loan retail book, with each driver stored as its own block of columns. |
| `run_walk.py` | 128 coalition runs of the engine; the sequential and reversed bridges, the Shapley attribution, the roll-forward, the migration matrix and the tie-outs. |
| `export_trace.py` | Pulls five sample loans and the macro scalars so the workbook can rebuild them from first principles. |
| `build_excel.py` | Builds the workbook. |
| `build_powerbi.py` | Builds the Power BI star schema. |
| `output/` | Every intermediate result as CSV. |
| `output/powerbi/` | `fact_loan_ecl.csv` (30,045 rows), `fact_driver_bridge.csv`, four dimensions, and `dax_measures.txt` (24 measures). |
| `reserve_walk.html` | The summary page — the one-page answer, the walk, the lineage diagram, the controls. |

## Running it

```bash
python3 run_walk.py        # ~40s: 128 full engine runs
python3 export_trace.py
python3 build_excel.py
python3 build_powerbi.py
```

Nothing beyond `numpy`, `pandas` and `openpyxl`.

---

## The model

```
ECL(loan) = Σ over months t of   marginal_PD(t) × LGD(t) × EAD(t) × DF(t)

  marginal_PD(t) = S(t−1) × h(t)                    hazard / survival form
  h(t)           = h0 × seasoning(mob) × macro_scalar(year, scenario)
  h0             = 1 − (1 − PD12_pit)^(1/12)
  LGD(t)         = LGD_base(segment) × loan_multiplier × lgd_macro_scalar
  EAD(t)         = annuity amortisation × prepayment decay,
                   or drawn + CCF × undrawn for revolving lines
  DF(t)          = (1 + EIR)^(−t/12)
```

Horizon is 12 months for Stage 1 and behavioural life for Stages 2 and 3.
Stage 3 loans are credit-impaired: PD = 1, so ECL is exposure × severity
discounted over the expected recovery lag.

**Staging.** Stage 3 at 90+ DPD or an impairment flag. Stage 2 at 30+ DPD,
or a relative PD deterioration of 2× against origination with a 50 bps
absolute floor, or a watchlist flag. Stage 1 otherwise.

**Macro.** A satellite model maps unemployment and GDP growth onto the
default hazard and house price growth onto LGD, per segment. Scalars hold
through a two-year reasonable-and-supportable period, then glide to the
through-the-cycle level over one year of reversion. Three scenarios,
probability-weighted.

**Reserves versus capital.** This is the same loss distribution a Basel
PD-LGD model works on, integrated at a different point. The capital model
takes the tail — worst-case default rate at 99.9%, capital as
LGD × (WCDR − PD). This takes the mean, and calibrates differently:
point-in-time rather than through-the-cycle PDs, best-estimate rather than
downturn LGD, explicit weighted scenarios rather than stress buried in a
quantile.

---

## The walk

Each driver is a switch that maps the opening state to the closing state
for one set of inputs. The engine is re-run for all 2⁷ = 128 combinations
of the seven switches, which gives:

- a **sequential bridge** in the standard presentation order,
- the **same bridge in a reversed order**, and
- a **Shapley attribution** — each driver's average marginal contribution
  over all 5,040 orderings, computed from the 128 coalition values.

| Driver | Standard | Reversed | Shapley |
|---|---:|---:|---:|
| Write-offs | (0.66) | (0.66) | (0.66) |
| Book movement | (0.16) | (0.43) | (0.32) |
| Credit quality | 2.91 | 3.34 | 3.13 |
| Collateral / LGD | 0.35 | 0.35 | 0.36 |
| Macro forecast | 1.37 | 1.30 | 1.34 |
| Model change | 0.12 | 0.06 | 0.09 |
| Overlay | 0.16 | 0.14 | 0.15 |
| **Total** | **4.09** | **4.09** | **4.09** |

The total is invariant. The split is not: reverse the order and credit
quality gains ₹0.43 cr while the book driver loses ₹0.28 cr, with no
underlying fact changing. The interaction between a bigger book and worse
credit has to go to one driver or the other, and a sequential walk gives
it to whichever is applied second.

Practical answer: fix one order in the accounting policy, apply it every
quarter so the series stays comparable, and hold the Shapley figures
alongside as a sense-check on how much of the split is convention.

---

## Verification

Nineteen independent checks pass, including:

- the bridge, the reversed walk and the Shapley attribution all sum to
  ₹4.0949 cr;
- the roll-forward closes, and the segment analysis ties to both the
  opening and the closing allowance;
- the Power BI fact table ties to the closing allowance across 30,045 rows;
- no loan carries ECL above its own EAD; staging and DPD never disagree;
- five sample loans, one per segment, rebuilt month by month in Excel
  formulas against the Python engine — maximum difference 7×10⁻¹³.

The workbook recalculates clean: 2,192 formulas, zero errors.

---

## CV line

> Extended a Basel-style PD-LGD credit risk model into an IFRS 9 ECL
> engine with staging and probability-weighted macro scenarios on a
> 14,400-loan, ₹2,015 cr retail book; built a quarter-on-quarter reserve
> walk attributing a 20.9% movement to volume, credit quality, macro,
> model and overlays across 128 model runs, with a Shapley cross-check on
> driver ordering and end-to-end data lineage documentation.

The portfolio is synthetic. The engine, the walk, the lineage and the
controls are not.
