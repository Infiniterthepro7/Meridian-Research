# 15-minute presentation script

## 0:00–1:00 — Decision

“The central decision is whether Finance’s 3.1% or Risk’s 4.4% describes this October loan book. I rebuilt DPD from due schedules and eligible payments, resolved borrowers conservatively, and reconciled both reports at loan level. The reconstructed figure is in between, but the source loan-account balance does not tie to its own manifest. I will show both the risk result and the source limit before recommending actions.”

## 1:00–4:00 — Can we trust the delivery?

Open `outputs/file_reconciliation.csv`. Explain that 16 of the 17 files listed in the manifest pass row and amount controls. The exception is `loan_accounts.csv`: 8,366 delivered rows versus 8,266 expected, with 8,264 distinct loan IDs. Its source principal totals about ₹7.420bn instead of the ₹9.745bn control. The October CBS snapshot has 8,266 loans and matches ₹9.745bn, so it is the denominator for the shared NPA comparison. Keep the loan account file unchanged and show its exception rows in `data_quality_log.csv`.

Open `outputs/warehouse_comparison.csv`: show loan-level balance and dimension differences between the October CBS and DWH snapshots; the file contains 84 flagged field/loan comparisons.

## 4:00–7:30 — How DPD was rebuilt

Open `outputs/loan_dpd_sep_oct.csv` and trace one loan. Explain FIFO allocation: only successful payments count, bounced attempts do not, and a success linked to a reversal is removed. A partial EMI payment leaves the original overdue clock running; due date is day one. Show Standard/SMA-0/SMA-1/SMA-2/NPA boundaries from the supplied matrix. If one resolved borrower has an NPA, all of that borrower’s loans become NPA.

Show `outputs/dpd_risk_reconciliation.csv` and the class bridge. The field-by-field table retains calculated DPD, Risk DPD and their difference; no unexplained aggregate percentage is substituted for loan evidence.

## 7:30–10:00 — One NPA bridge

Open `outputs/npa_summary.csv`. State the values shown there verbatim. Finance and Risk values are recomputed from their report rows, while reconstructed NPA uses the CBS snapshot balance and the loan-level DPD/identity result. Open `outputs/finance_risk_true_reconciliation.csv` and `finance_reconciliation_bridge.csv` to explain the loans and rupees behind the differences.

“The result is an operational reconstruction on a manifest-matched balance base. It is not a regulatory filing sign-off until the source loan-account/control conflict and unresolved customer records are closed.”

## 10:00–12:30 — Four CRO panels

Open `submission/Project_Ekatra_CRO_Dashboard.xlsx`. Demonstrate the Region, Product, Source bank and Sourcing channel selectors. Point out that KPI cards and the four chart panels recalculate. Change the SMA-2 stress assumption on `Assumptions` and show the incremental provision update. Open `Authority`, `Watchlist`, `BranchRisk`, `ProductRisk`, `Collections`, `MovementDetail` and `BranchTargets` for supporting rows.

Explain that the October CBS close is available but the pack has no September balance snapshot. The September opening balance is therefore a labelled estimate, not a source-reported figure. Show the six-month branch collection efficiency and the cohort tests. The late-month test uses the 26th onward and includes Wilson confidence intervals; channel/vintage results are observational.

## 12:30–14:00 — Decisions

Recommend that recovery officers be prioritized using validated overdue principal and collection efficiency, with a 30-day review loop. Do not quote a staffing cost: the case pack has no officer cost or capacity data. Require second-line review where a sanction exceeds the exact grade/product delegation limit; use the breach table by branch and officer. Before April 2027, close identity, balance, schedule, and customer-quality controls and add a reconciled month-end snapshot process.

## 14:00–15:00 — Close

“The most important result is not a single percentage in isolation. It is a repeatable loan-level calculation, a numerical bridge to both departments, and a source-control exception that defines what still blocks regulatory reliance. If the authoritative balance file or approved borrower identity crosswalk changes, rerun this model before changing branch powers.”
