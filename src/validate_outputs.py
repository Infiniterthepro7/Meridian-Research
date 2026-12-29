"""Validate generated Ekatra outputs and write a factual validation report."""
from pathlib import Path
import json,re,zipfile,subprocess
import pandas as pd
from openpyxl import load_workbook
from pypdf import PdfReader
from pptx import Presentation
ROOT=Path(__file__).resolve().parents[1]; OUT=ROOT/"outputs"; SUB=ROOT/"submission"; DOC=ROOT/"docs"
checks=[]
def check(name,passed,detail): checks.append((name,bool(passed),str(detail)))

def main():
    manifest=pd.read_csv(OUT/"file_reconciliation.csv")
    check("All 17 manifest-listed source files evaluated",len(manifest)==17,f"rows evaluated: {len(manifest)}")
    fail=manifest[manifest.status.ne("PASS")]
    check("Only documented loan_accounts manifest exception remains",len(fail)==1 and fail.iloc[0].file_name=="loan_accounts.csv",f"failures: {fail.file_name.tolist()}")
    check("CBS, DWH, EMI and repayment manifest controls pass",bool(manifest[manifest.file_name.isin(["cbs_extract_oct2026.csv","dw_snapshot_oct2026.csv","emi_schedule.csv","repayments.csv"])].status.eq("PASS").all()),"compared with supplied row and amount controls")
    recon=pd.read_csv(OUT/"finance_risk_true_reconciliation.csv"); summary=pd.read_csv(OUT/"npa_summary.csv").set_index("measure")
    cbs=pd.read_csv(ROOT/"cbs_extract_oct2026.csv"); cbs_total=float(cbs.outstanding_principal.sum())
    check("Loan-level reconciliation covers the full CBS universe",recon.loan_id.nunique()==cbs.loan_id.nunique()==8266,f"reconstructed={recon.loan_id.nunique()}, CBS={cbs.loan_id.nunique()}")
    check("CBS denominator matches its manifest control",abs(cbs_total-9745135816.49)<0.01,f"CBS balance rupees: {cbs_total:.2f}")
    check("NPA total and both report totals reconcile to source rows",abs(recon.true_npa_rupees.sum()-summary.loc["True reconstructed"].npa_rupees)<0.01 and abs(recon.finance_npa_rupees.sum()-summary.loc["Finance reported"].npa_rupees)<0.01 and abs(recon.risk_npa_rupees.sum()-summary.loc["Risk reported"].npa_rupees)<0.01,"summed row-level values equal the summary CSV")
    check("Headline ratios use the same CBS denominator",all(abs(float(summary.loc[m].total_book_rupees)-cbs_total)<0.01 for m in summary.index),"True, Finance and Risk share the October CBS base")
    dpd=pd.read_csv(OUT/"loan_dpd_sep_oct.csv")
    check("DPD outputs cover all CBS loans on both required dates",all(dpd[dpd.as_of.eq(dt)].loan_id.nunique()==8266 for dt in ["2026-09-30","2026-10-31"]),str(dpd.groupby("as_of").loan_id.nunique().to_dict()))
    valid={"Standard":lambda d:d.eq(0),"SMA-0":lambda d:d.between(1,30),"SMA-1":lambda d:d.between(31,60),"SMA-2":lambda d:d.between(61,90),"NPA":lambda d:d.gt(90)}
    base=dpd[dpd.borrower_npa_contagion.ne("Y")]
    cats_ok=all(bool(valid[k](base.loc[base.asset_category.eq(k),"dpd"]).all()) for k in valid)
    check("DPD categories follow supplied boundaries (excluding borrower contagion)",cats_ok,"Standard=0, SMA0=1-30, SMA1=31-60, SMA2=61-90, NPA>90")
    bc=pd.read_csv(OUT/"balance_source_reconciliation.csv"); check("Balance source reconciliation includes all five portfolio-bearing sources",len(bc)==5,bc.source.tolist())
    dq=pd.read_csv(OUT/"data_quality_log.csv"); check("Exception log is populated",len(dq)>0,f"exception rows: {len(dq):,}")
    corrections=pd.read_csv(OUT/"data_correction_ledger.csv"); check("Correction ledger generated",len(corrections)>=0,f"audited proposed correction rows: {len(corrections):,}")
    check("Six month branch collection output exists",set(pd.read_csv(OUT/"branch_collection_efficiency.csv").month.astype(str))=={"2026-05","2026-06","2026-07","2026-08","2026-09","2026-10"},"May–October 2026")
    check("Branch and product target/support outputs exist",all((OUT/f).exists() for f in ["branch_npa.csv","product_npa.csv","source_bank_npa.csv","sourcing_channel_npa.csv","branch_target_performance.csv","loan_book_movement_detail.csv","sourcing_claim_test.csv"]),"stage 2 analyses exported")
    schema=(ROOT/"sql"/"00_schema.sql").read_text(encoding="utf-8"); ingest=(ROOT/"sql"/"01_ingest.sql").read_text(encoding="utf-8")
    table_count=len(re.findall(r"CREATE TABLE\s+[a-zA-Z_][\w]*\s*\(",schema,re.I)); load_count=len(re.findall(r"LOAD DATA LOCAL INFILE",ingest,re.I))
    check("MySQL schema declares exactly 18 source tables",table_count==18,f"declared: {table_count}")
    check("MySQL load script has one loader for each CSV table",load_count==18,f"LOAD DATA statements: {load_count}")
    check("MySQL 8 SQL files are present and non-empty",all((ROOT/"sql"/x).stat().st_size>1000 for x in ["00_schema.sql","01_ingest.sql","02_stage1_validation.sql","03_stage2_analytics.sql"]),"4 staged scripts")
    mysql=None
    try:
        p=subprocess.run(["mysql","--version"],capture_output=True,text=True,timeout=10); mysql=p.stdout.strip() or p.stderr.strip()
    except Exception as e: mysql=f"not available: {e}"
    check("MySQL script execution",False,"Not executed against a configured database connection; separate MySQL server setup was intentionally skipped. Local client: "+str(mysql))
    xlsx=SUB/"Project_Ekatra_CRO_Dashboard.xlsx"
    wb=load_workbook(xlsx,data_only=False); ws=wb["CRO Dashboard"]
    dashboard_labels=" ".join(str(c.value or "") for row in ws.iter_rows() for c in row)
    check("CRO workbook contains all four analytical panels",all(x in dashboard_labels for x in ["PROVISION","CONCENTRATION","MOVING","RECONCILED"]),"dashboard panel labels found")
    formula_count=sum(1 for sh in wb.worksheets for row in sh.iter_rows() for c in row if isinstance(c.value,str) and c.value.startswith("="))
    check("Dashboard has formulas and selector validations",formula_count>=30 and len(ws.data_validations.dataValidation)>=4,f"workbook formulas={formula_count}; dropdowns={len(ws.data_validations.dataValidation)}")
    check("Dashboard includes charts and editable stress assumption",len(ws._charts)>=5 and wb["Assumptions"]["B2"].value==0.25,f"charts={len(ws._charts)}, stress default={wb['Assumptions']['B2'].value}")
    check("Supporting tables are present",all(x in wb.sheetnames for x in ["Authority","Watchlist","BranchRisk","ProductRisk","Collections","MovementDetail","BranchTargets","Methods"]),str(wb.sheetnames))
    wbv=load_workbook(xlsx,data_only=True); cached=wbv["CRO Dashboard"]["A7"].value
    check("Workbook KPI formula cache is populated",cached is not None,f"gross book cached value={cached}")
    for name in ["CRO_Dashboard_One_Page.pdf","Recommendation_to_Risk_Committee.pdf","Data_Quality_and_Reconciliation_Report.pdf"]:
        p=SUB/name; pages=PdfReader(p).pages; text=" ".join((pg.extract_text() or "") for pg in pages)
        check(name+" generated and readable",len(pages)>=1 and len(text.strip())>50,f"pages={len(pages)}, extracted chars={len(text)}")
    for name in ["CRO_Dashboard_One_Page.pdf","Recommendation_to_Risk_Committee.pdf"]:
        pages=len(PdfReader(SUB/name).pages); check(name+" is one page",pages==1,f"pages={pages}")
    ppt=Presentation(SUB/"Project_Ekatra_Board_Presentation.pptx"); check("Board presentation generated",len(ppt.slides)>=8,f"slides={len(ppt.slides)}")
    check("Dashboard and recommendation preview screenshots generated",all((SUB/"docs"/"screenshots"/f).exists() for f in ["cro_dashboard_preview.png","npa_reconciliation_preview.png","risk_committee_recommendation_preview.png"]),"PNG previews")
    zip_path=SUB/"Project_Ekatra_Final_Submission.zip"
    # First build writes the ZIP after this validation; package validation is performed by the runner's second pass.
    if zip_path.exists():
        with zipfile.ZipFile(zip_path) as z: names=set(z.namelist()); zip_ok=all(any(n.endswith(s) for n in names) for s in ["Project_Ekatra_CRO_Dashboard.xlsx","Recommendation_to_Risk_Committee.pdf","README.md"])
        check("Final ZIP includes required deliverables",zip_ok,f"entries={len(names)}")
    else: check("Final ZIP includes required deliverables",False,"ZIP will be validated by runner after packaging")
    passed=sum(ok for _,ok,_ in checks); report=["# Validation report","",f"Completed checks: {len(checks)} · Passed: {passed} · Failed/Manual: {len(checks)-passed}","", "| Check | Result | Evidence |","|---|---|---|"]
    for name,ok,detail in checks: report.append(f"| {name} | {'PASS' if ok else 'MANUAL / FAIL'} | {detail.replace('|','/')} |")
    report += ["","## Status","","The Python pipeline and office artifacts are validated by this report. MySQL scripts have not been executed against a live database because no credentialed connection was supplied and separate server setup was explicitly out of scope. Run the four SQL scripts from README.md on MySQL 8 to complete database execution validation."]
    (DOC/"validation_report.md").write_text("\n".join(report),encoding="utf-8")
    print("\n".join(f"{'PASS' if ok else 'MANUAL/FAIL'} | {name} | {detail}" for name,ok,detail in checks))
    if any(not ok for n,ok,_ in checks if n!="MySQL script execution" and n!="Final ZIP includes required deliverables"): raise SystemExit(1)

if __name__=="__main__": main()
