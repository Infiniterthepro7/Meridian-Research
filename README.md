# Project Ekatra — Meridian Crest Bank

Reproducible implementation of the supplied Stage 0/1/2/3 case briefs. The source files in the project root are read-only inputs; generated CSVs and deliverables are written to `outputs/` and `submission/`.

## Requirements

- Python 3.10 or later
- MySQL 8 only if you want to execute the SQL layer
- Windows PowerShell or Command Prompt

## Build all deliverables

From the project root:

```powershell
python -m pip install -r requirements.txt
python run_project.py
```

The build runs the CSV pipeline, emits the MySQL load script with paths for this checkout, creates analytical outputs, builds the Excel model and PDFs/PPTX, validates generated files, and creates `submission/Project_Ekatra_Final_Submission.zip`.

## Execute the MySQL 8 layer

Run `python run_project.py` first so the audit log and borrower identity crosswalk exist. Ensure `local_infile` is enabled on the MySQL server and client. From Command Prompt at the project root:

```text
python src\generate_ingest.py
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\00_schema.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\01_ingest.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\02_stage1_validation.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\03_stage2_analytics.sql
```

`00_schema.sql` recreates the case database and tables. `01_ingest.sql` loads all 18 CSVs without changing their source files. `02_stage1_validation.sql` imports the Python audit log and runs the manifest, DWH and EMI checks. `03_stage2_analytics.sql` loads the identity crosswalk and creates the MySQL 8 DPD, borrower contagion, reconciliation, concentration and collection views.

## Key outputs

- `outputs/data_quality_log.csv` — exception-level audit log
- `outputs/file_reconciliation.csv`, `outputs/balance_source_reconciliation.csv`, `outputs/warehouse_comparison.csv` — row and money controls
- `outputs/loan_dpd_sep_oct.csv`, `outputs/dpd_risk_reconciliation.csv` — DPD on both dates and Risk comparison
- `outputs/finance_risk_true_reconciliation.csv`, `outputs/npa_summary.csv` — loan-level and headline NPA bridge
- `outputs/branch_collection_efficiency.csv`, `outputs/loan_book_movement.csv`, `outputs/sourcing_claim_test.csv` — Stage 2 analysis
- `submission/Project_Ekatra_CRO_Dashboard.xlsx` — formula-driven four-panel CRO model
- `submission/CRO_Dashboard_One_Page.pdf`, `submission/Recommendation_to_Risk_Committee.pdf`, `submission/Data_Quality_and_Reconciliation_Report.pdf`
- `submission/Project_Ekatra_Board_Presentation.pptx`

## Requested hand-in files

The submission folder also contains the six named hand-in items:

1. `submission/Solution_Document.pdf` — implementation approach, methods, results, assumptions, limitations, and execution guide.
2. `submission/MeridianCrest_Solution.sql` — consolidated MySQL 8 script, generated from the staged SQL scripts.
3. `submission/Data_Quality_Log.csv` — exception-level audit log.
4. `submission/Results/` — Stage 2 analytical CSV exports.
5. `submission/Stage3_Workbook.xlsx` — Excel model, panels, and CRO dashboard.
6. `submission/Recommendation.pdf` — one-page risk committee recommendation.

The full reproducible build is still `python run_project.py`; it regenerates these named files and the final ZIP.

## Material source limitations

The supplied `loan_accounts.csv` contains 8,366 rows against a manifest expectation of 8,266 and its recorded principal is about ₹7.420bn versus the ₹9.745bn manifest control. It contains 8,264 distinct loan IDs; the CBS snapshot contains 8,266 and matches the manifest total. The analysis therefore uses the CBS October snapshot for the common loan-book balance denominator, selects the latest loan-account version for loan terms, and flags missing/duplicate account records rather than filling them.

No September principal snapshot was supplied. September balances in the movement panel are estimates from the CBS October close and estimated October principal collections; the model states this assumption. Month-end disbursement tests define late-month as a first disbursement on or after the 26th and report confidence intervals for loan incidence; they are observational comparisons, not causal conclusions. Identity matching uses vendor mappings and exact valid PAN only; uncertain/fuzzy matches are left unresolved.

Check `docs/validation_report.md` after the build for the latest validation status and any manual MySQL execution still needed.
