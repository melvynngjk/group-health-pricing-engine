# Group Health & Corporate Benefits Pricing Engine

**An Excel/VBA pricing model for a 5-year corporate group hospitalisation contract, built from Singapore public data.**

The model projects each employee's expected inpatient claims, discounts them on the Singapore Government Securities (SGS) yield curve, and solves for a level annual gross premium. It includes automated sensitivity testing, census data validation and full documentation.

![Results dashboard](images/dashboard.png)

> Self-directed learning project (v1.1, November 2026). The 30-employee census is fictional and some expense loadings are illustrative placeholders. See [Disclaimer](#disclaimer).

---

## Key results (base case, v1.1)

| Metric | Value |
| --- | --- |
| Level annual gross premium | **S$34,208** (S$1,140 per employee, Year 1 headcount) |
| Present value of expected claims | S$119,112 |
| Expected loss ratio | 72.5% |
| Annuity-due factor (5 years) | 4.8028 |
| Blended medical trend | 10.19% a year |
| Year 1 severity (2027 dollars) | S$8,434 per admission |

Valuation basis: SGS yield curve as at 30 Sep 2026; contract Year 1 = 2027; 30 employees.

---

## What the model does

1. **Validates the census.** Checks for blank or duplicate IDs, invalid gender codes and out-of-range ages. Errors stop the model; auto-corrected issues are logged as warnings.
2. **Projects expected claims** for every employee for 5 years using a frequency-severity framework, with age-banded rating factors, medical trend and ageing.
3. **Discounts** each year's claims at its term-specific SGS spot rate.
4. **Solves an equation of value** for a level annual gross premium, including risk margin, fixed expenses and percentage loadings.
5. **Reports** results on a dashboard with charts and a last-run timestamp, and ranks the assumptions that drive the premium most.

---

## Method

**Expected claims** for an employee in projection year *t*:

$$\text{Cost}_t = \text{Frequency} \times \text{Severity} \times (1+i)^{t-1} \times \text{Age factor}$$

This is the compound-distribution result $E[S] = E[N] \times E[X]$, so the result is a pure premium.

**Present value of claims**, assuming claims are paid at the end of each year:

$$PV = \sum_{t=1}^{5} \text{Claims}_t \cdot \frac{1}{(1+s_t)^t}$$

where $s_t$ is the SGS spot rate for term $t$.

**Level gross premium**, paid at the start of each year (annuity-due):

$$P = \frac{PV_{\text{claims}} \cdot (1 + \text{risk margin}) + F \cdot \ddot{a}}{\ddot{a} \cdot (1 - \text{commission} - \text{expense ratio} - \text{profit margin})}$$

Percentage loadings are divided out because they are charged on the premium itself, not on claims.

### Key assumptions

| Assumption | Value | Basis |
| --- | --- | --- |
| Admission frequency | Male 0.0814, female 0.0855 per person per year | MOH acute hospital admission rates, ages 15–64, 2024 |
| Severity (2024 dollars) | S$6,304 per admission | Admission-weighted blend: 81.65% public (S$4,082, DRG Z61A Ward B1, rolled from 2023) + 18.35% private (S$15,700) |
| Severity (Year 1, 2027) | S$8,434 | 2024 blend trended 3 years at the medical trend |
| Private claim-dollar weight | 45.7% | Derived: 18.35% × 15,700 ÷ 6,304 |
| Medical trend | 10.19% a year | 45.7% × 16.9% private trend + 54.3% × 2.7% healthcare CPI + 1.0% public-to-private mix drift |
| Age factors | 5 bands (20–64), normalised | Length-of-stay evidence; normalised to a population-weighted average of 1.0 |
| Discount rates | SGS spot curve, 1–5 years | MAS benchmark yields as at 30 Sep 2026; 3- and 4-year interpolated |
| Loadings | Commission 10%, expenses 8%, profit 5%, risk margin 5%, fixed S$300 a year | Illustrative placeholders |

**Two weighting choices, on purpose:** severity uses *admission* weights (an average bill per admission), while the trend uses *claim-dollar* weights (where the claim dollars actually go).

---

## Key insights

Premium change from shocking one assumption at a time:

| Scenario | Premium change |
| --- | --- |
| Private admission share 25% (base 18.35%) | **+19.46%** |
| Private severity +20% | +12.35% |
| Frequency +10% | +9.89% |
| Commission 15% (base 10%) | +6.94% |
| Mix drift 2% (base 1%) | +4.73% |
| Interest rates −1% | +1.18% |
| Interest rates +1% | −1.16% |
| Private trend 15.5% (WTW 2025) | −2.93% |
| Mix drift 0% | −4.54% |
| Private trend 13.0% (Aon employer trend) | −7.96% |
| Private admission share 15% | −9.63% |

![Premium sensitivity](images/sensitivity_chart.png)

- **The public/private hospital mix is the biggest pricing risk.** One input moves average severity, the dollar weight and the trend at the same time, and its effect is asymmetric. A corporate workforce may use private hospitals more than the national average.
- **Interest rates barely move the premium.** Both claims and premiums are discounted, so only the timing gap between them is exposed: an asset-liability (duration) matching idea.
- **Loadings are divided out, not added.** A 5-point commission increase raises the premium 6.94% (0.77 ÷ 0.72).
- **Normalising age factors avoided about 21% overpricing.** Raw factors averaged 1.209 across the Singapore population.
- **Trend compounds over 8 years** (3 years of trending to 2027 plus 5 contract years), so its source matters.

---

## Model design and controls

- **Inputs, calculations and outputs on separate sheets**, with every assumption in one named cell next to its source.
- **Named ranges** throughout, so code and formulas survive row insertions.
- **Census validation** with an audit trail: errors stop the model; warnings are logged.
- **Automated sensitivity testing** that saves, shocks, reruns, records and restores each assumption, with error handling that restores the original value if a run fails. Only input cells are shocked, never formula cells.
- **Hand checks and regression tests** after every code change.
- **Documentation:** ReadMe, Methodology (method, sources, rationale, 15 limitations, insights) and a Decisions log of every change.

---

## Skills demonstrated

**Excel:** named ranges, Name Manager, INDEX, SUMPRODUCT, COUNTIF, formula-driven assumptions, linear interpolation, charts, form-control buttons, dashboard design.

**VBA:** modular procedures, loops and nested loops, conditional logic, user-defined functions, dynamic ranges, input validation, error handling (`On Error GoTo`), automated scenario testing.

**Actuarial:** frequency-severity modelling, rating factors and normalisation, medical trend, spot-rate discounting, annuity-due, equation of value, gross premium loading, loss ratio, sensitivity analysis, model governance.

---

## How to run

1. Download `GroupHealth_Forecast_v1.1.xlsm` (desktop Excel for Windows; macros do not run in Excel Online).
2. Open it and click **Enable Content** to allow macros. If Windows blocks it, right-click the file → **Properties** → tick **Unblock** → OK.
3. Go to the **Results** sheet and click **Run Model**, then optionally **Run Sensitivity**.
4. Change assumptions on the **Assumptions** sheet and rerun.

To review the code without opening Excel, see [`vba/modPricing.bas`](vba/modPricing.bas).

---

## Repository structure

```
group-health-pricing-engine/
├── README.md
├── GroupHealth_Forecast_v1.1.xlsm   Excel model with VBA
├── vba/
│   └── modPricing.bas               Exported VBA module
├── docs/
│   └── Methodology.pdf              ReadMe, Results and Methodology sheets
└── images/
    ├── dashboard.png
    └── sensitivity_chart.png
```

**Workbook sheets:** ReadMe, Results, Assumptions, Census, YieldCurve, HistFreq, Sensitivity, Validation, Projection, Decisions, Methodology.

**VBA procedures:** `RunModel`, `ValidateCensus`, `LogIssue`, `ProjectClaims`, `GetAgeFactor`, `CalcPremium`, `RunSensitivity`.

---

## Limitations and next steps

Main limitations (all 15 are documented in the Methodology sheet):

- Expected values only, so the risk margin is not yet quantified.
- Severity uses median bills (likely understated) and a public figure from one condition against an overall private median.
- Age affects severity only; older employees are also admitted more often.
- National population data, not insured-group experience.
- Closed group; end-of-year claim timing; benefit design (deductibles, limits) not modelled.

Planned improvements:

- Monte Carlo simulation with Poisson claim frequency to quantify the risk margin.
- Age-banded frequency from the MOH admission tables.
- Market-based expense and commission loadings.

---

## Data sources

- MOH, [Hospital Admission Rates by Age and Sex 2024](https://www.moh.gov.sg/others/resources-and-statistics/--healthcare-institution-statistics-hospital-admission-rates-by-age-and-sex-hospital-admission-rates-by-age-and-sex-2024/)
- MOH, [DRG Z61A Bill Information](https://www.moh.gov.sg/managing-expenses/bills-and-fee-benchmarks/cost-financing/drg-z61a-bill-information/) and hospital bill sizes workbook (2023 discharges)
- CNA, [Integrated Shield Plan rider changes FAQ](https://www.channelnewsasia.com/singapore/changes-integrated-shield-plan-riders-faq-5490106) (private hospital median bill, 2024)
- SMA, [A Healthy Private Healthcare Ecosystem is Beneficial](https://www.sma.org.sg/news/2025/August/A-Healthy-Private-Healthcare-Ecosystem-is-Beneficial-2) (public/private acute admission split, 2024)
- WTW, [Double-digit medical cost increases projected to persist into 2026 in Singapore](https://www.wtwco.com/en-sg/news/2025/11/double-digit-medical-cost-increases-projected-to-persist-into-2026-and-beyond-in-singapore) (Global Medical Trends Survey 2026)
- Aon, [Global Medical Trends Report 2026](https://www.aon.com/getmedia/cf38720c-1fa5-4ba7-b3fc-cb9a6034bdb7/Global-Medical-Trends-Report-2026.pdf)
- MOH, [Consumer Price Indices (CPI) and Household Healthcare Expenditure](https://www.moh.gov.sg/others/resources-and-statistics/consumer-price-indices--cpi----household-healthcare-expenditure/)
- MOH, [Managing healthcare cost increases](https://www.moh.gov.sg/newsroom/managing-healthcare-cost-increases/) (parliamentary reply, 2 Nov 2020: average length of stay 6.9 days aged 65+ vs 3.9 days below 65, 2019 data)
- SingStat, [Singapore residents by age group](https://tablebuilder.singstat.gov.sg/table/TS/M810011) (end-June 2024)
- MAS, [SGS benchmark prices and yields](https://eservices.mas.gov.sg/statistics/fdanet/BenchmarkPricesAndYields.aspx)

---

## Version history

| Version | Date | Changes |
| --- | --- | --- |
| v1.1 | Nov 2026 | Blended public/private severity trended to 2027; claim-dollar-weighted medical trend derived from data; updated 2024 MOH frequency; Year 1 = 2027; redesigned sensitivity scenarios |
| v1.0 | Oct 2026 | First release: pricing engine, sensitivity testing, census validation, dashboard and documentation |

---

## Disclaimer

This is a self-directed learning project, not a pricing model used by any insurer. The employee census is fictional, some loadings are illustrative placeholders, and the results should not be used for actual pricing decisions.

## Author

Melvyn Ng Jun Kang

Aspiring actuarial analyst in Singapore, passed SOA Exams P and FM.
