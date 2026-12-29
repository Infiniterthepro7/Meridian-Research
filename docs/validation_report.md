# Validation report

Completed checks: 31 · Passed: 30 · Failed/Manual: 1

| Check | Result | Evidence |
|---|---|---|
| All 17 manifest-listed source files evaluated | PASS | rows evaluated: 17 |
| Only documented loan_accounts manifest exception remains | PASS | failures: ['loan_accounts.csv'] |
| CBS, DWH, EMI and repayment manifest controls pass | PASS | compared with supplied row and amount controls |
| Loan-level reconciliation covers the full CBS universe | PASS | reconstructed=8266, CBS=8266 |
| CBS denominator matches its manifest control | PASS | CBS balance rupees: 9745135816.49 |
| NPA total and both report totals reconcile to source rows | PASS | summed row-level values equal the summary CSV |
| Headline ratios use the same CBS denominator | PASS | True, Finance and Risk share the October CBS base |
| DPD outputs cover all CBS loans on both required dates | PASS | {'2026-09-30': 8266, '2026-10-31': 8266} |
| DPD categories follow supplied boundaries (excluding borrower contagion) | PASS | Standard=0, SMA0=1-30, SMA1=31-60, SMA2=61-90, NPA>90 |
| Balance source reconciliation includes all five portfolio-bearing sources | PASS | ['loan_accounts', 'cbs_extract_oct2026', 'dw_snapshot_oct2026', 'finance_npa_oct2026', 'risk_npa_oct2026'] |
| Exception log is populated | PASS | exception rows: 9,806 |
| Correction ledger generated | PASS | audited proposed correction rows: 1,297 |
| Six month branch collection output exists | PASS | May–October 2026 |
| Branch and product target/support outputs exist | PASS | stage 2 analyses exported |
| MySQL schema declares exactly 18 source tables | PASS | declared: 18 |
| MySQL load script has one loader for each CSV table | PASS | LOAD DATA statements: 18 |
| MySQL 8 SQL files are present and non-empty | PASS | 4 staged scripts |
| MySQL script execution | MANUAL / FAIL | Not executed against a configured database connection; separate MySQL server setup was intentionally skipped. Local client: mysql  Ver 8.0.32 for Win64 on x86_64 (MySQL Community Server - GPL) |
| CRO workbook contains all four analytical panels | PASS | dashboard panel labels found |
| Dashboard has formulas and selector validations | PASS | workbook formulas=48; dropdowns=4 |
| Dashboard includes charts and editable stress assumption | PASS | charts=6, stress default=0.25 |
| Supporting tables are present | PASS | ['ProvisionModel', 'ReconModel', 'BranchRisk', 'ProductRisk', 'Collections', 'CollectionDetail', 'Movement', 'MovementDetail', 'BranchTargets', 'RecoveryAllocation', 'BranchAuthority', 'Authority', 'Watchlist', 'AgeCohorts', 'Assumptions', 'CRO Dashboard', 'ReconDetail', 'DashboardModel', 'Methods'] |
| Workbook KPI formula cache is populated | PASS | gross book cached value=9745135816.49 |
| CRO_Dashboard_One_Page.pdf generated and readable | PASS | pages=1, extracted chars=108 |
| Recommendation_to_Risk_Committee.pdf generated and readable | PASS | pages=1, extracted chars=89 |
| Data_Quality_and_Reconciliation_Report.pdf generated and readable | PASS | pages=2, extracted chars=2708 |
| CRO_Dashboard_One_Page.pdf is one page | PASS | pages=1 |
| Recommendation_to_Risk_Committee.pdf is one page | PASS | pages=1 |
| Board presentation generated | PASS | slides=8 |
| Dashboard and recommendation preview screenshots generated | PASS | PNG previews |
| Final ZIP includes required deliverables | PASS | entries=173 |

## Status

The Python pipeline and office artifacts are validated by this report. MySQL scripts have not been executed against a live database because no credentialed connection was supplied and separate server setup was explicitly out of scope. Run the four SQL scripts from README.md on MySQL 8 to complete database execution validation.