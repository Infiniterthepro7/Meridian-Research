-- Stage 1 checks. All findings are additive audit rows; raw source rows are not deleted or updated.
USE meridian_ekatra;
CREATE TABLE IF NOT EXISTS dq_exception (
 exception_id BIGINT NOT NULL AUTO_INCREMENT PRIMARY KEY, check_name VARCHAR(80) NOT NULL,
 source_table VARCHAR(64) NOT NULL, record_key VARCHAR(100) NULL, field_name VARCHAR(64) NULL,
 source_value TEXT NULL, corrected_value TEXT NULL, rupee_impact DECIMAL(18,2) NULL,
 severity VARCHAR(10) NOT NULL, explanation VARCHAR(500) NULL, created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
) ENGINE=InnoDB;
TRUNCATE TABLE dq_exception;
LOAD DATA LOCAL INFILE 'D:/Aryan/HCL_Meridian/outputs/data_quality_log.csv'
INTO TABLE dq_exception CHARACTER SET utf8mb4
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\n' IGNORE 1 LINES
(@source_table,@check_name,@record_key,@field_name,@source_value,@corrected_value,@rupee_impact,@severity,@explanation)
SET source_table=@source_table,check_name=@check_name,record_key=NULLIF(@record_key,''),field_name=NULLIF(@field_name,''),
 source_value=NULLIF(@source_value,''),corrected_value=NULLIF(@corrected_value,''),rupee_impact=NULLIF(@rupee_impact,''),severity=@severity,explanation=NULLIF(@explanation,'');

-- Manifest row count and declared control sums.
CREATE OR REPLACE VIEW v_manifest_reconciliation AS
SELECT m.file_name,m.expected_rows,
 CASE m.file_name
  WHEN 'branches.csv' THEN (SELECT COUNT(*) FROM branches)
  WHEN 'cbs_extract_oct2026.csv' THEN (SELECT COUNT(*) FROM cbs_extract_oct2026)
  WHEN 'collateral.csv' THEN (SELECT COUNT(*) FROM collateral)
  WHEN 'customer_contacts.csv' THEN (SELECT COUNT(*) FROM customer_contacts)
  WHEN 'customers.csv' THEN (SELECT COUNT(*) FROM customers)
  WHEN 'disbursements.csv' THEN (SELECT COUNT(*) FROM disbursements)
  WHEN 'dw_snapshot_oct2026.csv' THEN (SELECT COUNT(*) FROM dw_snapshot_oct2026)
  WHEN 'emi_schedule.csv' THEN (SELECT COUNT(*) FROM emi_schedule)
  WHEN 'finance_npa_oct2026.csv' THEN (SELECT COUNT(*) FROM finance_npa_oct2026)
  WHEN 'legacy_id_map.csv' THEN (SELECT COUNT(*) FROM legacy_id_map)
  WHEN 'loan_accounts.csv' THEN (SELECT COUNT(*) FROM loan_accounts)
  WHEN 'nach_mandates.csv' THEN (SELECT COUNT(*) FROM nach_mandates)
  WHEN 'officers.csv' THEN (SELECT COUNT(*) FROM officers)
  WHEN 'products.csv' THEN (SELECT COUNT(*) FROM products)
  WHEN 'regions.csv' THEN (SELECT COUNT(*) FROM regions)
  WHEN 'repayments.csv' THEN (SELECT COUNT(*) FROM repayments)
  WHEN 'risk_npa_oct2026.csv' THEN (SELECT COUNT(*) FROM risk_npa_oct2026)
  WHEN 'load_manifest.csv' THEN (SELECT COUNT(*) FROM load_manifest) END AS actual_rows,
 m.control_column,m.control_total,
 CASE m.file_name WHEN 'loan_accounts.csv' THEN (SELECT SUM(CAST(outstanding_principal AS DECIMAL(16,2))) FROM loan_accounts)
  WHEN 'cbs_extract_oct2026.csv' THEN (SELECT SUM(outstanding_principal) FROM cbs_extract_oct2026)
  WHEN 'dw_snapshot_oct2026.csv' THEN (SELECT SUM(outstanding_principal) FROM dw_snapshot_oct2026)
  WHEN 'emi_schedule.csv' THEN (SELECT SUM(emi_due) FROM emi_schedule)
  WHEN 'repayments.csv' THEN (SELECT SUM(amount) FROM repayments) END AS actual_control_total
FROM load_manifest m;

-- Finance/Risk/CBS/DWH key and amount mismatches; a row per affected loan.
CREATE OR REPLACE VIEW v_warehouse_reconciliation AS
SELECT COALESCE(c.loan_id,d.loan_id) loan_id,
 CASE WHEN c.loan_id IS NULL THEN 'MISSING_IN_CBS' WHEN d.loan_id IS NULL THEN 'MISSING_IN_DW'
  WHEN c.branch_code<>d.branch_code OR c.product_code<>d.product_code OR c.cbs_asset_class<>d.cbs_asset_class THEN 'DIMENSION_MISMATCH'
  WHEN ABS(c.outstanding_principal-d.outstanding_principal)>0.01 THEN 'BALANCE_MISMATCH' ELSE 'MATCH' END comparison_status,
 c.outstanding_principal cbs_balance,d.outstanding_principal dw_balance,
 d.outstanding_principal-c.outstanding_principal balance_delta
FROM cbs_extract_oct2026 c LEFT JOIN dw_snapshot_oct2026 d USING(loan_id)
UNION ALL
SELECT d.loan_id,'EXTRA_IN_DW',NULL,d.outstanding_principal,NULL FROM dw_snapshot_oct2026 d
LEFT JOIN cbs_extract_oct2026 c USING(loan_id) WHERE c.loan_id IS NULL;

-- Clean customer candidate fields. These expressions are proposed values only; source columns remain intact.
CREATE OR REPLACE VIEW v_customer_clean_candidate AS
SELECT c.customer_id,c.customer_name,
 TRIM(REGEXP_REPLACE(c.customer_name,'[[:space:]]+',' ')) clean_name,
 c.pan,UPPER(REGEXP_REPLACE(c.pan,'[^A-Za-z0-9]','')) clean_pan,
 CASE WHEN UPPER(REGEXP_REPLACE(c.pan,'[^A-Za-z0-9]','')) REGEXP '^[A-Z]{3}[PC][A-Z][0-9]{4}[A-Z]$' THEN 1 ELSE 0 END pan_valid,
 c.date_of_birth,c.kyc_status
FROM customers c;

-- EMI amount review uses the Stage 1 specified PMT formula; deviations remain flagged for review.
CREATE OR REPLACE VIEW v_loan_term_checks AS
SELECT l.record_id,l.loan_id,l.sanction_amount,l.interest_rate,l.tenure,l.emi_amount,
 CAST(l.sanction_amount AS DECIMAL(18,2))*((CAST(l.interest_rate AS DECIMAL(10,6))/1200)*POWER(1+CAST(l.interest_rate AS DECIMAL(10,6))/1200,CAST(l.tenure AS UNSIGNED)))/
 NULLIF(POWER(1+CAST(l.interest_rate AS DECIMAL(10,6))/1200,CAST(l.tenure AS UNSIGNED))-1,0) calculated_emi,
 CAST(l.emi_amount AS DECIMAL(18,2))-CAST(l.sanction_amount AS DECIMAL(18,2))*((CAST(l.interest_rate AS DECIMAL(10,6))/1200)*POWER(1+CAST(l.interest_rate AS DECIMAL(10,6))/1200,CAST(l.tenure AS UNSIGNED)))/
 NULLIF(POWER(1+CAST(l.interest_rate AS DECIMAL(10,6))/1200,CAST(l.tenure AS UNSIGNED))-1,0) emi_delta
FROM loan_accounts l WHERE l.loan_id IS NOT NULL;

SELECT * FROM v_manifest_reconciliation ORDER BY file_name;
SELECT comparison_status,COUNT(*) loan_count,SUM(balance_delta) balance_delta FROM v_warehouse_reconciliation GROUP BY comparison_status;
SELECT * FROM v_loan_term_checks WHERE ABS(emi_delta)>1;
