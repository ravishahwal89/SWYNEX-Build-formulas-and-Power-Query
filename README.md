# SWYNEX - Build formulas and Power Query (Task 02)
Advanced Excel MIS Internship | Operations reporting (simulated project) | all data is SYNTHETIC practice data.

## Files
| File | Purpose |
|---|---|
| `Task02_Formula_Workbook.xlsx` | Formula workbook (SUMIFS summary, Power Query landing sheet, validation) |
| `practice-data.csv` | Original supplied input, unchanged (160 records, 6 fields) |
| `power-query-team-summary.pq` | Power Query (M) code, same as the PowerQuery_M sheet |
| `validation-results.csv` | Tests T01-T05: expected, observed, pass/fail, evidence |

## Workflow (original to output)
1. `practice-data.csv` -> `Data` sheet (Excel table `tblData`), values unchanged.
2. `row_check` column flags non-numeric values, bad dates, negative cost or unknown team (0 rows flagged).
3. `SUMIFS_Summary`: SUMIFS/COUNTIFS by team + variance, achievement %, control-total reconciliation, chart.
4. Power Query: `tblData` -> types -> trim team -> group by team -> variance -> load to `PQ_Team_Summary!A8`.
5. `Validation` compares SUMIFS with independent totals and with the Power Query output.

## Results (fictional units)
| Team | Records | Target | Actual | Cost | Variance | Achievement |
|---|---|---|---|---|---|---|
| Operations | 53 | 7,115 | 7,602 | 1,449 | 487 | 106.8% |
| Sales | 55 | 7,015 | 8,364 | 1,514 | 1,349 | 119.2% |
| Support | 52 | 5,926 | 7,378 | 1,396 | 1,452 | 124.5% |
| **Total** | **160** | **20,056** | **23,344** | **4,359** | **3,288** | **116.4%** |

## How to reproduce
Open the workbook in desktop Excel (2016+/365). Follow the steps on the `PowerQuery_M` sheet to load the query; `PQ_Team_Summary` then shows PASS or FAIL against SUMIFS.

## Assumptions
Variance = Actual - Target; Achievement % = Actual / Target; team list = the 3 teams in the file; no missing values, duplicates or bad dates exist in the supplied file (checked).

## Limitations
- T05 (SUMIFS vs Power Query) stays PENDING until the query is loaded in desktop Excel; it is not marked passed without observed evidence.
- SUMIFS ranges cover rows 2-161; extend them if rows are added.
- T02/T03 use small SYNTHETIC test blocks inside the workbook (`Test_Empty`, `Test_Violation`).
