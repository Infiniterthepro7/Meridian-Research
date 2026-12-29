-- Stage 2 analytical views. Run after 00_schema.sql, 01_ingest.sql and 02_stage1_validation.sql.
USE meridian_ekatra;

-- Net payment is full successful cash less successful payments reversed by a linked reversal.
-- Bounced attempts and reversals themselves do not count as collections.
CREATE OR REPLACE VIEW v_net_successful_payment AS
SELECT p.payment_id,p.loan_id,p.payment_date,p.amount,r.reversal_date
FROM repayments p LEFT JOIN (
 SELECT reversal_of,MIN(payment_date) reversal_date FROM repayments WHERE payment_status='REVERSED' GROUP BY reversal_of
) r ON r.reversal_of=p.payment_id
WHERE p.payment_status='SUCCESS';

-- FIFO DPD logic: a payment clears oldest dues first. Cumulative paid cash is compared with
-- cumulative EMI due by due date. A partial balance remains overdue and keeps the original clock.
CREATE OR REPLACE VIEW v_loan_dpd_sep_oct AS
WITH latest_account AS (
 SELECT * FROM (SELECT a.*,ROW_NUMBER() OVER(PARTITION BY a.loan_id ORDER BY a.load_timestamp DESC,a.record_id DESC) rn
  FROM loan_accounts a WHERE a.loan_id IS NOT NULL) q WHERE rn=1
), loan_universe AS (
 SELECT c.loan_id,COALESCE(a.customer_id,f.customer_id) customer_id,c.branch_code,COALESCE(a.product,c.product_code) product,a.source_system,a.sourcing_channel,
  CAST(c.outstanding_principal AS DECIMAL(18,2)) outstanding_principal
 FROM cbs_extract_oct2026 c LEFT JOIN latest_account a USING(loan_id)
 LEFT JOIN finance_npa_oct2026 f USING(loan_id)
), cutoffs AS (
 SELECT DATE('2026-09-30') as_of UNION ALL SELECT DATE('2026-10-31') as_of
), due_by_cutoff AS (
 SELECT c.as_of,e.loan_id,e.instalment_no,e.due_date,e.emi_due,
  SUM(e.emi_due) OVER(PARTITION BY c.as_of,e.loan_id ORDER BY e.due_date,e.instalment_no ROWS UNBOUNDED PRECEDING) cum_due
 FROM cutoffs c JOIN emi_schedule e ON e.due_date<=c.as_of
), paid_by_cutoff AS (
 SELECT c.as_of,p.loan_id,SUM(p.amount) paid_amount
 FROM cutoffs c JOIN v_net_successful_payment p ON p.payment_date<=c.as_of
  AND (p.reversal_date IS NULL OR p.reversal_date>c.as_of)
 GROUP BY c.as_of,p.loan_id
), first_unpaid AS (
 SELECT d.as_of,d.loan_id,MIN(d.due_date) oldest_unpaid_due
 FROM due_by_cutoff d LEFT JOIN paid_by_cutoff p ON p.as_of=d.as_of AND p.loan_id=d.loan_id
 WHERE d.cum_due>COALESCE(p.paid_amount,0)+0.005
 GROUP BY d.as_of,d.loan_id
), base AS (
 SELECT c.as_of,l.loan_id,l.customer_id,l.branch_code,l.product,l.source_system,l.sourcing_channel,
  CAST(l.outstanding_principal AS DECIMAL(18,2)) outstanding_principal,
  COALESCE(DATEDIFF(c.as_of,u.oldest_unpaid_due)+1,0) dpd
 FROM cutoffs c CROSS JOIN loan_universe l
 LEFT JOIN first_unpaid u ON u.as_of=c.as_of AND u.loan_id=l.loan_id
), classified AS (
 SELECT b.*,CASE WHEN dpd=0 THEN 'Standard' WHEN dpd<=30 THEN 'SMA-0' WHEN dpd<=60 THEN 'SMA-1' WHEN dpd<=90 THEN 'SMA-2' ELSE 'NPA' END dpd_category
 FROM base b
)
SELECT * FROM classified;

-- Borrower-level NPA contagion needs a reviewed identity crosswalk. The clean pipeline exports
-- customer_identity.csv; load it as an analyst-curated table before publishing this view.
CREATE TABLE IF NOT EXISTS customer_identity (
 customer_id VARCHAR(15) NOT NULL PRIMARY KEY, resolved_borrower_id VARCHAR(30) NOT NULL,
 match_basis VARCHAR(30) NOT NULL, approved_by VARCHAR(100) NULL, approved_at DATETIME NULL
) ENGINE=InnoDB;
TRUNCATE TABLE customer_identity;
LOAD DATA LOCAL INFILE 'D:/Aryan/HCL_Meridian/outputs/customer_identity.csv'
INTO TABLE customer_identity CHARACTER SET utf8mb4
FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '"' LINES TERMINATED BY '\n' IGNORE 1 LINES
(@customer_id,@resolved_borrower_id,@match_basis)
SET customer_id=@customer_id,resolved_borrower_id=@resolved_borrower_id,match_basis=@match_basis;

CREATE OR REPLACE VIEW v_true_npa_oct AS
WITH dp AS (SELECT * FROM v_loan_dpd_sep_oct WHERE as_of=DATE('2026-10-31')),
 borrower_npa AS (SELECT DISTINCT COALESCE(i.resolved_borrower_id,dp.customer_id) borrower_id
  FROM dp LEFT JOIN customer_identity i USING(customer_id) WHERE dp.dpd_category='NPA')
SELECT dp.*,CASE WHEN n.borrower_id IS NOT NULL THEN 'NPA' ELSE dp.dpd_category END asset_category
FROM dp LEFT JOIN customer_identity i USING(customer_id)
LEFT JOIN borrower_npa n ON n.borrower_id=COALESCE(i.resolved_borrower_id,dp.customer_id);

CREATE OR REPLACE VIEW v_finance_risk_reconciliation AS
SELECT t.loan_id,t.customer_id,t.branch_code,t.product,t.source_system,t.sourcing_channel,
 t.outstanding_principal,t.dpd,t.asset_category,
 f.asset_class finance_class,f.outstanding_principal finance_balance,
 r.asset_class risk_class,r.dpd risk_dpd,r.outstanding_principal risk_balance,
 CASE WHEN t.asset_category='NPA' THEN t.outstanding_principal ELSE 0 END true_npa_rupees,
 CASE WHEN f.asset_class='NPA' THEN f.outstanding_principal ELSE 0 END finance_npa_rupees,
 CASE WHEN r.asset_class='NPA' THEN r.outstanding_principal ELSE 0 END risk_npa_rupees
FROM v_true_npa_oct t LEFT JOIN finance_npa_oct2026 f USING(loan_id)
LEFT JOIN risk_npa_oct2026 r USING(loan_id);

CREATE OR REPLACE VIEW v_branch_npa AS
SELECT branch_code,COUNT(*) loans,SUM(outstanding_principal) book_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END) npa_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END)/NULLIF(SUM(outstanding_principal),0) npa_ratio
FROM v_true_npa_oct GROUP BY branch_code;
CREATE OR REPLACE VIEW v_product_npa AS
SELECT product,COUNT(*) loans,SUM(outstanding_principal) book_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END) npa_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END)/NULLIF(SUM(outstanding_principal),0) npa_ratio
FROM v_true_npa_oct GROUP BY product;
CREATE OR REPLACE VIEW v_npa_source_bank AS
SELECT source_system,COUNT(*) loans,SUM(outstanding_principal) book_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END) npa_rupees
FROM v_true_npa_oct GROUP BY source_system;
CREATE OR REPLACE VIEW v_npa_sourcing_channel AS
SELECT sourcing_channel,COUNT(*) loans,SUM(outstanding_principal) book_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END) npa_rupees
FROM v_true_npa_oct GROUP BY sourcing_channel;

-- Monthly collection efficiency: cumulative eligible payments at each due-month end are
-- allocated to the oldest outstanding installment; the allocation is attributed to its due month.
CREATE OR REPLACE VIEW v_monthly_collection_efficiency AS
WITH RECURSIVE months AS (
 SELECT DATE('2026-05-01') month_start UNION ALL SELECT DATE_ADD(month_start,INTERVAL 1 MONTH) FROM months WHERE month_start<'2026-10-01'
), dues AS (
 SELECT m.month_start,e.loan_id,e.instalment_no,e.due_date,e.emi_due,
  SUM(e.emi_due) OVER(PARTITION BY m.month_start,e.loan_id ORDER BY e.due_date,e.instalment_no ROWS UNBOUNDED PRECEDING) cumulative_due,
  SUM(e.emi_due) OVER(PARTITION BY m.month_start,e.loan_id ORDER BY e.due_date,e.instalment_no ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING) prior_due
 FROM months m JOIN emi_schedule e ON e.due_date<DATE_ADD(m.month_start,INTERVAL 1 MONTH)
), paid AS (
 SELECT m.month_start,p.loan_id,SUM(p.amount) cumulative_paid
 FROM months m JOIN v_net_successful_payment p ON p.payment_date<DATE_ADD(m.month_start,INTERVAL 1 MONTH)
  AND (p.reversal_date IS NULL OR p.reversal_date>=DATE_ADD(m.month_start,INTERVAL 1 MONTH))
 GROUP BY m.month_start,p.loan_id
), allocation AS (
 SELECT d.month_start,d.loan_id,d.emi_due,
  LEAST(d.emi_due,GREATEST(0,COALESCE(p.cumulative_paid,0)-COALESCE(d.prior_due,0))) collected
 FROM dues d LEFT JOIN paid p ON p.month_start=d.month_start AND p.loan_id=d.loan_id
)
SELECT l.branch_code,DATE_FORMAT(a.month_start,'%Y-%m') due_month,SUM(a.emi_due) amount_due,
 SUM(a.collected) amount_collected,SUM(a.collected)/NULLIF(SUM(a.emi_due),0) collection_efficiency
FROM allocation a JOIN cbs_extract_oct2026 l ON l.loan_id=a.loan_id
WHERE a.due_date>=a.month_start AND a.due_date<DATE_ADD(a.month_start,INTERVAL 1 MONTH)
GROUP BY l.branch_code,a.month_start;

-- Primary analyst query: defensible gross NPA, measured on principal rupees.
SELECT SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END) npa_rupees,
 SUM(outstanding_principal) book_rupees,
 SUM(CASE WHEN asset_category='NPA' THEN outstanding_principal ELSE 0 END)/NULLIF(SUM(outstanding_principal),0) gross_npa_ratio
FROM v_true_npa_oct;
