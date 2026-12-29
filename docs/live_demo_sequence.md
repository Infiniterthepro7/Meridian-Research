# Live demo sequence (5–7 minutes)

1. Open Command Prompt at the extracted project root.
2. Run `python run_project.py`. Confirm `outputs/run_summary.json`, the workbook, PDFs, PPTX and final ZIP are written.
3. Open `outputs/file_reconciliation.csv`. Expected genuine source exception: loan_accounts 8,366 vs 8,266 manifest rows and balance total differs from the manifest; source files remain intact.
4. Open `outputs/loan_dpd_sep_oct.csv`, filter `as_of=2026-10-31`, then select a loan and compare its oldest unpaid due date with `repayments.csv` and `emi_schedule.csv`.
5. Open `outputs/finance_risk_true_reconciliation.csv`; compare `true_npa_rupees`, `finance_npa_rupees`, `risk_npa_rupees`, and the two difference columns for the same loan.
6. Open `submission/Project_Ekatra_CRO_Dashboard.xlsx` → `CRO Dashboard`. Change selectors in C4/F4/I4/L4; verify all cards and panel charts update. Change `Assumptions!B2` from 25% to 50%; verify SMA-2 stress uplift changes.
7. Open `Authority` and `Watchlist` tabs to inspect loan-level actions, then show the one-page PDFs and PPTX.

Expected headline output is generated in `outputs/npa_summary.csv`; do not memorize or hardcode it. It is recalculated from the source files on each run.
