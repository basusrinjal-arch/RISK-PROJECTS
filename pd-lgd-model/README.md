# PD-LGD Credit Risk Model

Expected loss (EL) and unexpected loss (UL) for a single borrower, then for two and three borrowers with and without correlated defaults, each checked against a Monte Carlo simulation. A separate tab applies the Vasicek single-factor model to turn a point-in-time PD into capital and risk-weighted assets.

**Headline:** correlation lifts unexpected loss about 13% on the three-loan book (₹57,581 → ₹64,990), and a 0.8% point-in-time PD implies a 22.3% worst-case default rate.

Case study with charts: https://basusrinjal-arch.github.io/#case-pd-lgd

## The workbook

`PD_LGD_Credit_Risk_Model.xlsx`

| Tab | What it does |
|---|---|
| Single Borrower | EL = EAD × PD × LGD and UL = √(PD(1−PD)) × LGD × EAD, analytically and by simulation |
| 2 Borrowers With No Correlation | Portfolio EL and UL when defaults are independent |
| 2 Borrowers With Correlation | Correlated defaults at ρ = 0.3 using correlated normal draws |
| 3 Borrowers With Correlation | Pairwise correlations 0.30, 0.10 and 0.25; Cholesky decomposition of the correlation matrix; loss covariance matrix |
| Vasicek Capital | Basel "other retail" correlation, PIT → TTC PD via the Gaussian copula, worst-case default rate, capital K and RWA |
| Credit Ratings | Nine rating grades (AAA to C) with PD bands, average PIT PD, exposure and copula correlation per grade |

## Results

**Unexpected loss, independent vs correlated (₹)**

| Book | Independent | Correlated |
|---|---:|---:|
| Two loans (ρ = 0.3) | 18,520 | 20,955 |
| Three loans | 57,581 | 64,990 |

**Analytical vs Monte Carlo.** The simulated columns use `RAND()`, so they change every time the workbook recalculates. For one borrower, and for two independent loans, they settle around the analytical figures; single-borrower EL, for example, is ₹2,00,000 analytically.

For the two linked loans, expected loss does the same, but simulated unexpected loss settles near ₹19,184 against ₹20,955 from the formula. The formula takes ρ = 0.3 as the correlation between the defaults. The simulation takes it as the correlation between the borrowers' asset values, which leaves the defaults only about 0.08 correlated. The three-loan book behaves the same way: simulated unexpected loss settles near ₹59,400 against ₹64,990 from the formula.

**Cholesky factor of the three-loan correlation matrix**

|  | Loan 1 | Loan 2 | Loan 3 |
|---|---:|---:|---:|
| Loan 1 | 1.000 | | |
| Loan 2 | 0.300 | 0.954 | |
| Loan 3 | 0.100 | 0.231 | 0.968 |

Multiplying independent standard normal draws by this lower-triangular matrix gives correlated asset values; a loan defaults when its value falls below Φ⁻¹(PD).

**Vasicek capital for one retail exposure**

1. Inputs: EAD ₹20,000, LGD 35%, modelled point-in-time PD 0.8%.
2. Basel "other retail" asset correlation from the PD: 12.83%.
3. Gaussian copula inversion gives a through-the-cycle PD of 3.4%.
4. Worst-case default rate at 99.9% confidence: 22.3%.
5. Capital K = EAD × LGD × (WCDR − PD) ≈ ₹1,317.
6. Risk-weighted assets = 12.5 × K ≈ ₹16,468.

## Notes

- The Credit Ratings tab was originally linked to a separate default dataset. In this copy those figures are stored as values, so the workbook opens without external links.
- Exposures are illustrative inputs set up for the exercise.
