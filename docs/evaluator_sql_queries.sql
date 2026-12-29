USE meridian_ekatra;

-- 1. Verify table inventory.
SELECT table_name FROM information_schema.tables WHERE table_schema='meridian_ekatra' ORDER BY table_name;

-- 2. Manifest row/control comparison.
SELECT * FROM v_manifest_reconciliation ORDER BY file_name;

-- 3. October DPD and RBI class distribution.
SELECT dpd_category,COUNT(*) loan_count,SUM(outstanding_principal) balance_rupees
FROM v_true_npa_oct GROUP BY dpd_category ORDER BY FIELD(dpd_category,'Standard','SMA-0','SMA-1','SMA-2','NPA');

-- 4. Finance / Risk / reconstructed NPA bridge on the same October CBS balance base.
SELECT SUM(true_npa_rupees) calculated_npa_rupees,SUM(finance_npa_rupees) finance_npa_rupees,
 SUM(risk_npa_rupees) risk_npa_rupees,SUM(outstanding_principal) book_rupees,
 SUM(true_npa_rupees)/SUM(outstanding_principal) calculated_ratio,
 SUM(finance_npa_rupees)/SUM(outstanding_principal) finance_ratio,
 SUM(risk_npa_rupees)/SUM(outstanding_principal) risk_ratio
FROM v_finance_risk_reconciliation;

-- 5. Largest branch NPA exposures.
SELECT * FROM v_branch_npa ORDER BY npa_rupees DESC LIMIT 10;

-- 6. Branch collection efficiency for the last six supplied months.
SELECT * FROM v_monthly_collection_efficiency ORDER BY branch_code,due_month;

-- 7. Loan-level comparison for evaluator-selected loan id.
SELECT * FROM v_finance_risk_reconciliation WHERE loan_id='MCL0100000';
