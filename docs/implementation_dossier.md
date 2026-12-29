# Project Ekatra — Implementation Dossier

**Meridian Crest Bank · Hubballi Zone · As of 31 October 2026**  
**Prepared:** 18 December 2026  
**Purpose:** Record the requirements, implementation approach, calculation methods, evidence, findings, validation status, and operating instructions for the completed hackathon solution.

## 1. Executive summary

Project Ekatra asks whether a merged bank can trust its loan data, what its October 2026 loan book's NPA position is, why Finance and Risk reported different ratios, and what the Board should do. This implementation processes the delivered source files without modifying them, applies documented cleansing and identity rules, calculates DPD from EMI schedules and eligible repayments, reconciles loan balances and classifications to Finance and Risk, and prepares an Excel CRO dashboard and committee materials.

The reconstructed October gross NPA is **₹368,788,124.63 (₹36.88 crore; 3.7843%)** on the October CBS principal denominator of **₹9,745,135,816.49 (₹974.51 crore)**. Finance's supplied NPA is **₹300,211,953.77 (3.0806%)** and Risk's is **₹430,734,123.24 (4.4200%)**. On the common CBS denominator, reconstructed NPA is ₹68,576,170.86 above Finance and ₹61,945,998.61 below Risk. The Finance-to-Risk spread is ₹130,522,169.47.

There is a material source limitation: the `loan_accounts.csv` delivery has 8,366 rows versus its manifest's 8,266 and a balance of ₹7,419,532,108.34 versus the manifest's ₹9,745,135,816.49. The CBS snapshot, by contrast, contains 8,266 loans and ties to its manifest total. Consequently the October CBS is used as the NPA denominator and balance authority; loan-account rows supply loan terms after version selection. Missing or duplicate data is logged, not invented or silently deleted.

The Python processing and generated office artifacts passed 30 of 31 checks. The remaining check is explicitly manual: the SQL scripts have not been executed against a live, credentialed MySQL database. The local MySQL 8.0.32 client is present, but no service/connection was supplied, and no separate server was installed.

## 2. Authoritative requirements and source inventory

The requirements were read from the supplied `Stage_1_Can_We_Trust_the_Data.pdf`, `Stage_2_How_Bad_Is_the_Loan_Book.pdf`, `Stage_3_What_Should_the_Board_Do.pdf`, `Meridian_Crest_Bank_Context.pdf`, `data_dictionary.pdf` / `Meridian_Crest_Bank_Data_Dictionary.pdf`, and the reference workbooks `rbi_norms_reference.xlsx`, `delegation_matrix.xlsx`, and `branch_targets.xlsx`. The Stage PDFs govern stage deliverables; the dictionary governs source schema; supplied reference matrices govern the case-specific thresholds and limits.

The source set comprises 18 CSVs: `branches`, `cbs_extract_oct2026`, `collateral`, `customer_contacts`, `customers`, `disbursements`, `dw_snapshot_oct2026`, `emi_schedule`, `finance_npa_oct2026`, `legacy_id_map`, `loan_accounts`, `load_manifest`, `nach_mandates`, `officers`, `products`, `regions`, `repayments`, and `risk_npa_oct2026`. Original CSVs and Excel reference workbooks remain untouched.

See `docs/requirements_traceability.csv` for requirement-by-requirement links to source, implementation, output, status, and caveat. The project includes the original instruction PDFs in the root and in the final ZIP.

## 3. Implementation layout

| Path | Role |
|---|---|
| `sql/00_schema.sql` | MySQL 8 database and 18 source-table definitions from the data dictionary |
| `sql/01_ingest.sql` | 18 `LOAD DATA LOCAL INFILE` loaders |
| `sql/02_stage1_validation.sql` | Manifest, data-quality, warehouse, and EMI controls |
| `sql/03_stage2_analytics.sql` | DPD, borrower contagion, Finance/Risk reconciliation, concentration, and collection views |
| `src/pipeline.py` | Reproducible Python ingestion, audit, cleansing, identity, DPD, reconciliation and analytical CSV generation |
| `src/generate_ingest.py` | Rebuilds loader statements with local source file paths |
| `src/deliverables.py` | Creates the workbook, reports, recommendation, presentation and visual previews |
| `src/validate_outputs.py` | Artifact and numeric consistency checks; writes the validation report |
| `run_project.py` | Orchestrates the complete build, validation, document sync and ZIP packaging |
| `outputs/` | Generated exception, reconciliation, DPD, NPA, concentration, collection, movement, provisioning and watchlist data |
| `submission/` | Final workbook, PDFs, PPTX, copied source/docs and ZIP package |

## 4. Requirements and methods by stage

### Stage 0 — database structure and ingestion

The schema defines the 18 source tables and dictionary-specified column types, primary keys, and foreign keys. Raw source tables are loaded as delivered using local-infile statements. The generated ingestion script handles quoted CSV content and source headers. Source files are never overwritten. The Python process independently reads the source CSVs as strings first, so data-quality checks retain original field representations before numeric/date conversion.

### Stage 1 — data trust and quality

**Manifest controls.** For each manifest row, actual row count is compared to expected row count. Where a control column exists, its numeric total is also compared, with a ₹0.01 tolerance. The output is `outputs/file_reconciliation.csv`.

**Key, null, and relationship checks.** Declared key duplicates and required-key blanks are logged with table, rule, record key and context. Relationships are checked for orphan links. Duplicate source rows are preserved; only the canonical analytical view selects a usable version where needed. Ambiguities remain visible in the audit log.

**Customer cleanup and identity.** PAN validity follows the provided 10-character pattern: five letters, four digits, final letter, with fourth character `P` or `C`. A primary valid mobile has ten digits and starts 6–9. Customer names and contacts are normalized into a clean output with exceptions retained. Identity matching first applies the supplied vendor legacy mapping, then exact valid PAN matching. No fuzzy/name-only merges are performed. Unresolved identities remain unresolved rather than being fabricated. Outputs include `customer_cleaning.csv` and `customer_identity.csv`.

**Loan canonicalization and terms.** Loan-account versions are ordered by load timestamp; latest timestamp is used for the canonical terms view. Duplicate versions remain in raw data and are logged. EMI is recalculated using the standard PMT formula, with monthly rate `annual_rate / 12 / 100`, principal `P`, and number of installments `n`: `EMI = P × r × (1+r)^n / ((1+r)^n − 1)`. A ₹1 tolerance is used. Exceptions cover unusable terms and mismatches. Loan maturity age is checked against 70; disbursed amount against sanctioned amount; first EMI date against first payout date.

**Disbursement, collateral, branch, and authority.** Disbursement totals and tranche/account links are checked. Branch/IFSC mappings and closed-branch mergers are represented in the clean book and mapping log. Collateral links, value availability, and gold LTV are checked. Case thresholds for gold are 85% up to ₹2.5 lakh, 80% above ₹2.5 lakh through ₹5 lakh, and 75% above ₹5 lakh. Officer grade/product limits are looked up from `delegation_matrix.xlsx`; breaches include excess rupees and are not removed.

**Auditability.** `outputs/data_quality_log.csv` contains 9,806 exception records. `outputs/data_correction_ledger.csv` contains 1,297 proposed/recorded normalization decisions. These logs preserve source value, rule, proposed corrected value, severity, record key, and amount context where available. Corrections are not written back to source data.

### Stage 2 — DPD, asset classification, reconciliation and analytics

**Payment eligibility.** Only successful repayments are considered. Bounced and failed attempts are excluded. A successful payment with a reversal effective on or before the calculation date is excluded as of that date; later reversals do not retroactively affect the earlier snapshot. Payments after the as-of date are excluded. Reversal references that do not resolve are logged.

**FIFO allocation and DPD.** For each loan and as-of date (30 September and 31 October 2026), eligible successful cash is applied to due EMIs in due-date/instalment order, oldest first. Partial payment does not reset the oldest unpaid clock. The oldest due date with more than ₹0.005 unpaid determines DPD, with the due date counted as day one: `DPD = max(0, (as_of_date − oldest_unpaid_due).days + 1)`. Future installments are not due. Loans without schedules are marked `UNCLASSIFIED` for schedule-derived DPD and logged, rather than silently treated as current.

**Categories and borrower contagion.** RBI/reference categories are Standard at zero DPD, SMA-0 at 1–30, SMA-1 at 31–60, SMA-2 at 61–90, and NPA above 90. After loan DPD classification, if any loan belonging to a resolved borrower is NPA, all that borrower's loans are classified NPA. Conservative unresolved borrower identities do not receive speculative contagion.

**Portfolio base and report bridge.** CBS October loan IDs define the portfolio universe and October principal denominator because the CBS control ties to the manifest and the loan-account file does not. For two loans missing account metadata, CBS supplies balance and report records supply customer lineage when possible; unavailable loan terms are left blank and logged. Finance and Risk reported NPA balances/classes are retained loan by loan alongside reconstructed category and CBS balance. Ratios use a common CBS denominator for comparable headline rates. Outputs: `finance_risk_true_reconciliation.csv`, `finance_reconciliation_bridge.csv`, `risk_reconciliation_bridge.csv`, and `npa_summary.csv`.

**Risk cuts and other tests.** Branch, product, source-bank and sourcing-channel outputs use canonical classifications and CBS balances. Collection efficiency is defined exactly as monthly collections against installments due divided by installments due for that month. Successful cash is allocated FIFO to installment due month; results cover May–October 2026. Loan-book movement uses October CBS close and an estimated September opening reconstructed from October close and eligible October cash/principal allocation; it is explicitly a proxy because no September principal snapshot was supplied. Late-month lending is tested with first payout on or after the 26th, and digital-source performance is compared as an observational cohort analysis; confidence intervals are included in the claim test. These comparisons are not causal estimates.

### Stage 3 — model and decision materials

**Workbook.** `Project_Ekatra_CRO_Dashboard.xlsx` has a CRO Dashboard sheet with four interactive selectors (Region, Product, Source Bank, Channel), formula-based KPI cards, four analytical panels, and six charts. The formulas refer to supporting Excel tables. Model inputs are separated on `Assumptions`, including an editable SMA-2 stress share (initially 25%) and supplied secured/unsecured NPA provision rates. Supporting tables include provisioning, reconciliation, branch/product risk, collections, movement, branch targets, recovery allocation, branch authority, delegation breaches, watchlist, and loan age cohorts.

**Provisioning and stress.** Per-loan provision rates are sourced from the provided RBI/reference matrix and supplied secured status. The stress control applies the incremental rate difference between the NPA provision assumption and the current SMA-2 provision to the selected share of SMA-2 balances. This is a scenario sensitivity, not a regulatory ECL forecast.

**Officer allocation and branch authority.** Exactly 25 recovery officers are allocated across branches in proportion to reconstructed NPA rupees using the largest-remainder (Hamilton) method, preserving an integer total of 25. Branch approval recommendations use observed delegation-limit breaches and are framed as control actions/dual approval recommendations; no unsupported cost per officer is invented because that input is absent.

**Files.** The dashboard is also exported as a one-page PDF. The risk committee receives a one-page recommendation. A two-page data quality/reconciliation report and an eight-slide presentation support the board discussion. The presentation script and live demo sequence are in `docs/`.

## 5. Headline numerical results

| Measure | NPA amount | Book denominator | Gross NPA ratio | NPA loans |
|---|---:|---:|---:|---:|
| Reconstructed | ₹368,788,124.63 | ₹9,745,135,816.49 | 3.7843% | 544 |
| Finance reported | ₹300,211,953.77 | ₹9,745,135,816.49 | 3.0806% | 413 |
| Risk reported | ₹430,734,123.24 | ₹9,745,135,816.49 | 4.4200% | 591 |

| Bridge | Rupees | Interpretation |
|---|---:|---|
| Reconstructed less Finance | +₹68,576,170.86 | Reconstructed NPA is higher |
| Reconstructed less Risk | −₹61,945,998.61 | Reconstructed NPA is lower |
| Risk less Finance | +₹130,522,169.47 | Difference between supplied departmental totals |

The dashboard and loan-level bridges preserve row-level amounts and category comparisons; the totals above are not hand-entered dashboard claims. DPD outputs cover 8,266 distinct CBS loans on each required date.

## 6. Source data discrepancies and impacts

| Issue | Evidence | Treatment and impact |
|---|---|---|
| `loan_accounts.csv` manifest mismatch | 8,366 rows vs 8,266 expected; 8,264 distinct IDs; amount ₹7,419,532,108.34 vs ₹9,745,135,816.49 control (−₹2,325,603,708.15) | Genuine source delivery/control inconsistency. Preserve rows, log duplicate IDs and use CBS October balances as denominator; account file remains terms source where usable. |
| CBS versus data warehouse | 8,235 warehouse loans; warehouse balance ₹9,690,487,458.87, a −₹54,648,357.62 difference from CBS; 84 loan/field comparison differences | Reported in `warehouse_comparison.csv`; no balancing or synthetic rows added. |
| Account metadata absent for two CBS/report loans | CBS universe is 8,266 while canonical account IDs are 8,264 | CBS provides loan balance; Finance/Risk customer lineage used where available. Missing terms remain blank and auditable, which can constrain term-specific metrics for those loans. |
| No September principal snapshot | No delivered September month-end loan balance source | September-to-October movement opening balance is an explicitly labeled estimate/proxy, not a directly observed figure. |
| No officer cost input | Reference/source pack contains no cost per recovery officer | Officer allocation is in headcount and risk-weighted rupees; budget cost is not fabricated. |
| Identity uncertainty | Vendor crosswalk and exact valid PAN only are trusted match bases | No fuzzy matching; unresolved matches can understate borrower contagion across separate IDs. |

These are source limitations, not implementation successes or failures. Exact row-level evidence is in the CSV outputs and exception log.

## 7. Validation evidence and limits

The generated `docs/validation_report.md` records 31 checks: 30 PASS and one MANUAL/FAIL. Passed checks cover manifest controls (with the loan-account exception isolated), CBS denominator, full CBS loan coverage, row-level/report total reconciliation, DPD date coverage and category boundaries, exception/correction logs, six-month collections, analytical output presence, 18 schema tables and 18 loaders, workbook selectors/formulas/charts/support tabs, formula cached value, readable PDFs, eight presentation slides, screenshots, and ZIP inclusion/integrity.

The one manual item is execution against MySQL. SQL files are MySQL 8 compatible by design and the local client reports 8.0.32, but an actual database service and credentialed connection were not provided. Therefore SQL runtime success is not claimed. Execute the SQL sequence in the README on the user's MySQL 8 instance to close that item. The Python pipeline is the executed reference implementation used to generate and validate the analytical outputs.

## 8. Reproduction and execution

From PowerShell in the project root:

```powershell
python -m pip install -r requirements.txt
python run_project.py
```

This runs the pipeline, regenerates local-path ingestion SQL, builds the workbook/reports/presentation, validates outputs, syncs the submission folder, and creates `submission/Project_Ekatra_Final_Submission.zip`. To rebuild only the loader, validate, and repackage after updating documentation:

```powershell
python run_project.py --package-only
```

To execute SQL, first run the Python build so that the audit and identity crosswalk CSVs exist. Enable MySQL `local_infile`, then execute from Command Prompt at the project root with the user's MySQL username and password:

```text
python src\generate_ingest.py
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\00_schema.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\01_ingest.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\02_stage1_validation.sql
mysql --local-infile=1 --default-character-set=utf8mb4 -u YOUR_USER -p < sql\03_stage2_analytics.sql
```

`sql/00_schema.sql` recreates the case database, so review that script before running it in a shared or production MySQL instance. The supplied dataset is simulated and case-specific.

## 9. Evaluator and presentation support

- `docs/evaluator_sql_queries.sql` contains sample evaluator queries.
- `docs/15_minute_presentation_script.md` provides the 15-minute spoken walkthrough.
- `docs/live_demo_sequence.md` describes the reproducible screen/demo sequence and expected outputs.
- `submission/docs/screenshots/` contains dashboard, reconciliation, and recommendation previews.
- `docs/requirements_traceability.csv` maps each requirement to code and evidence.

## 10. Complete generated output inventory

The `outputs/` directory contains: `balance_source_reconciliation.csv`, `branch_approval_recommendation.csv`, `branch_collection_efficiency.csv`, `branch_npa.csv`, `branch_provisioning.csv`, `branch_target_performance.csv`, `clean_loan_book.csv`, `collection_efficiency_detail.csv`, `customer_cleaning.csv`, `customer_identity.csv`, `data_correction_ledger.csv`, `data_quality_log.csv`, `delegation_breaches.csv`, `dpd_classification_bridge.csv`, `dpd_risk_reconciliation.csv`, `file_reconciliation.csv`, `finance_reconciliation_bridge.csv`, `finance_risk_true_reconciliation.csv`, `high_risk_watchlist.csv`, `loan_age_performance.csv`, `loan_book_movement.csv`, `loan_book_movement_detail.csv`, `loan_dpd_sep_oct.csv`, `npa_summary.csv`, `product_npa.csv`, `provisioning_detail.csv`, `recovery_officer_allocation.csv`, `risk_reconciliation_bridge.csv`, `source_bank_npa.csv`, `sourcing_channel_npa.csv`, `sourcing_claim_test.csv`, `warehouse_comparison.csv`, and `run_summary.json`.

Final presentation artifacts are in `submission/`: `Project_Ekatra_CRO_Dashboard.xlsx`, `CRO_Dashboard_One_Page.pdf`, `Recommendation_to_Risk_Committee.pdf`, `Data_Quality_and_Reconciliation_Report.pdf`, `Project_Ekatra_Board_Presentation.pptx`, and `Project_Ekatra_Final_Submission.zip`.

## 11. Reproducibility and interpretation statement

The source pack describes fictional organizations and simulated data. Results are case-study calculations governed by the supplied brief and reference workbooks; they are not an external audit opinion, live bank regulatory filing, or a claim about an actual institution. Keep source files immutable, retain the generated audit log with any downstream use, and rerun the pipeline when source inputs or approved reference assumptions change.
