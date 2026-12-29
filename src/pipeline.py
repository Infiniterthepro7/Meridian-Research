"""Project Ekatra reproducible pipeline. Source CSV files are never modified."""
from __future__ import annotations
import argparse, csv, json, math, re, shutil, sys, zipfile
from pathlib import Path
from datetime import date, datetime
import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings("ignore", category=UserWarning)
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs"
ASOF = [pd.Timestamp("2026-09-30"), pd.Timestamp("2026-10-31")]
CSV_FILES = ["branches","cbs_extract_oct2026","collateral","customer_contacts","customers","disbursements","dw_snapshot_oct2026","emi_schedule","finance_npa_oct2026","legacy_id_map","loan_accounts","nach_mandates","officers","products","regions","repayments","risk_npa_oct2026","load_manifest"]

def read(name):
    return pd.read_csv(ROOT / f"{name}.csv", dtype="string", keep_default_na=False, encoding="utf-8-sig")

def save(df, name):
    df.to_csv(OUT / f"{name}.csv", index=False, encoding="utf-8-sig")

def num(s):
    return pd.to_numeric(s, errors="coerce")

def main():
    OUT.mkdir(exist_ok=True)
    raw = {Path(f).stem: read(Path(f).stem) for f in ROOT.glob("*.csv")}
    exc=[]
    def issue(table, rule, key, field="", before="", after="", amount=0, severity="ERROR", detail=""):
        exc.append(dict(table=table,rule=rule,record_key=key,field=field,source_value=before,corrected_value=after,rupees=amount,severity=severity,detail=detail))

    # Manifest completeness and financial controls, one row per supplied file.
    man=raw["load_manifest"].copy(); rec=[]
    for _,m in man.iterrows():
        fn=m.file_name; tab=Path(fn).stem
        if tab not in raw:
            rec.append(dict(file_name=fn,expected_rows=int(m.expected_rows),actual_rows=0,row_variance=-int(m.expected_rows),control_column=m.control_column,expected_total=m.control_total,actual_total="",total_variance="",status="MISSING FILE")); continue
        d=raw[tab]; actual=len(d); variance=actual-int(m.expected_rows); at=""; tv=""; ok=(variance==0)
        if m.control_column:
            at=float(num(d[m.control_column]).sum()); tv=at-float(m.control_total); ok=ok and abs(tv)<=0.01
        rec.append(dict(file_name=fn,expected_rows=int(m.expected_rows),actual_rows=actual,row_variance=variance,control_column=m.control_column,expected_total=m.control_total,actual_total=at,total_variance=tv,status="PASS" if ok else "FAIL"))
        if not ok: issue("load_manifest","MANIFEST_CONTROL",fn, before=f"rows={m.expected_rows};total={m.control_total}",after=f"rows={actual};total={at}",amount=tv,detail="Source delivery does not match its manifest control.")
    save(pd.DataFrame(rec),"file_reconciliation")

    # Primary key duplicates and nullability checks are recorded, never discarded silently.
    pks={"regions":["region_id"],"branches":["ifsc"],"products":["product_code"],"officers":["officer_id"],"customers":["customer_id"],"customer_contacts":["contact_id"],"legacy_id_map":["pavanpur_customer_id"],"loan_accounts":["record_id"],"disbursements":["disbursement_id"],"collateral":["collateral_id"],"emi_schedule":["loan_id","instalment_no"],"repayments":["payment_id"],"nach_mandates":["mandate_id"],"finance_npa_oct2026":["loan_id"],"risk_npa_oct2026":["loan_id"],"cbs_extract_oct2026":["loan_id"],"dw_snapshot_oct2026":["loan_id"],"load_manifest":["file_name"]}
    required={"regions":["region_id","region_name","region_hq_city"],"branches":["ifsc","branch_code","source_system","branch_name","city","district","region_id","branch_status","opened_on"],"products":["product_code","product_name","secured_flag","max_tenure_months","min_rate","max_rate"],"officers":["officer_id","officer_name","grade","home_ifsc","joined_on","officer_status"],"customers":["customer_id"],"customer_contacts":["contact_id","customer_id","contact_type","is_primary"],"legacy_id_map":["pavanpur_customer_id","meridian_customer_id","match_basis","mapped_on"],"loan_accounts":["record_id"],"disbursements":["disbursement_id","loan_id","tranche_no"],"collateral":["collateral_id","loan_id"],"emi_schedule":["loan_id","instalment_no","due_date","emi_due","principal_component","interest_component"],"repayments":["payment_id","loan_id","payment_date","amount","payment_mode","payment_status"],"nach_mandates":["mandate_id","loan_id","debit_bank","account_last4","max_amount","start_date","mandate_status"],"finance_npa_oct2026":["loan_id","customer_id","branch_code","outstanding_principal","asset_class","report_date"],"risk_npa_oct2026":["loan_id","customer_id","branch_code","outstanding_principal","dpd","asset_class","report_date"],"cbs_extract_oct2026":["loan_id","branch_code","product_code","outstanding_principal","emi_amount","cbs_asset_class","extract_date"],"dw_snapshot_oct2026":["loan_id","branch_code","product_code","outstanding_principal","emi_amount","cbs_asset_class","dw_load_date"],"load_manifest":["file_name","source_system","extract_date","expected_rows","delivered_on"]}
    for t,keys in pks.items():
        d=raw[t]; dup=d.duplicated(keys,keep=False)
        for _,r in d.loc[dup].iterrows(): issue(t,"DUPLICATE_PRIMARY_KEY","|".join(str(r[k]) for k in keys),detail="Rows retained in raw source; ambiguous records excluded from unique clean view only where necessary.")
        for c in keys:
            for ix in d.index[d[c].eq("")]: issue(t,"MISSING_PRIMARY_KEY",str(ix),c,"","",detail="Source row retained.")
        for c in required.get(t,[]):
            for ix in d.index[d[c].eq("")]: issue(t,"MISSING_REQUIRED_VALUE",str(ix),c,"","",detail="Dictionary marks this field NOT NULL; source row retained for review.")

    # Factual row-level pipeline comparison, with missing/extra and changed fields.
    cbs=raw["cbs_extract_oct2026"].set_index("loan_id",drop=False); dw=raw["dw_snapshot_oct2026"].set_index("loan_id",drop=False)
    wh=[]
    for lid in sorted(set(cbs.index)|set(dw.index)):
        a=cbs.loc[lid] if lid in cbs.index else None; b=dw.loc[lid] if lid in dw.index else None
        if isinstance(a,pd.DataFrame): a=a.iloc[0]
        if isinstance(b,pd.DataFrame): b=b.iloc[0]
        if a is None or b is None:
            wh.append(dict(loan_id=lid,comparison="MISSING_IN_DW" if b is None else "EXTRA_IN_DW",field="loan_id",cbs_value="present" if a is not None else "",dw_value="present" if b is not None else "",rupee_delta="")); continue
        for col in ["branch_code","product_code","cbs_asset_class"]:
            if a[col]!=b[col]: wh.append(dict(loan_id=lid,comparison="FIELD_MISMATCH",field=col,cbs_value=a[col],dw_value=b[col],rupee_delta=""))
        delta=float(num(b.outstanding_principal))-float(num(a.outstanding_principal))
        if abs(delta)>0.005: wh.append(dict(loan_id=lid,comparison="BALANCE_MISMATCH",field="outstanding_principal",cbs_value=a.outstanding_principal,dw_value=b.outstanding_principal,rupee_delta=delta))
    save(pd.DataFrame(wh,columns=["loan_id","comparison","field","cbs_value","dw_value","rupee_delta"]),"warehouse_comparison")

    # Clean customer fields. Preserve both source and proposed values for auditable changes.
    cust=raw["customers"].copy(); cust["clean_name"]=cust.customer_name.str.replace(r"\s+"," ",regex=True).str.strip()
    cust["clean_pan"]=cust.pan.str.upper().str.replace(r"[^A-Z0-9]","",regex=True)
    cust["pan_valid"]=cust.clean_pan.str.fullmatch(r"[A-Z]{3}[PC][A-Z][0-9]{4}[A-Z]",na=False)
    contacts=raw["customer_contacts"].copy(); contacts["mobile_candidate"]=contacts.contact_value.str.replace(r"\D","",regex=True)
    mobile_rows=contacts[(contacts.contact_type.str.upper()=="MOBILE") & contacts.mobile_candidate.str.fullmatch(r"[6-9][0-9]{9}",na=False)].copy()
    mobile_rows["_primary_order"]=np.where(mobile_rows.is_primary.str.upper()=="Y",0,1)
    mobile_rows=mobile_rows.sort_values(["_primary_order","updated_on"],ascending=[True,False]).drop_duplicates("customer_id").set_index("customer_id")
    cust["clean_mobile"]=cust.customer_id.map(mobile_rows.mobile_candidate).fillna(""); cust["mobile_contact_id"]=cust.customer_id.map(mobile_rows.contact_id).fillna(""); cust["mobile_source_value"]=cust.customer_id.map(mobile_rows.contact_value).fillna(""); cust["mobile_valid"]=cust.clean_mobile.ne("")
    cust["cleaning_status"]=np.where(cust.clean_name.ne("")&cust.pan_valid&cust.mobile_valid,"CLEAN","UNRESOLVED")
    save(cust,"customer_cleaning")
    for _,r in cust.iterrows():
        if r.clean_name!=r.customer_name: issue("customers","NAME_NORMALIZED",r.customer_id,"customer_name",r.customer_name,r.clean_name,severity="INFO")
        if r.clean_pan!=r.pan: issue("customers","PAN_NORMALIZED",r.customer_id,"pan",r.pan,r.clean_pan,severity="INFO",detail="Trimmed separators and uppercased; PAN validity assessed independently.")
        if not r.pan_valid: issue("customers","PAN_INVALID_OR_MISSING",r.customer_id,"pan",r.pan,detail="PAN regex: 5 letters, 4 digits, final letter; fourth position P (individual) or C (company).")
        if not r.mobile_valid: issue("customers","MOBILE_INVALID_OR_MISSING",r.customer_id,"mobile",detail="No valid mobile contact found (10 digits, starting 6-9).")
    for _,r in contacts[(contacts.contact_type.str.upper()=="MOBILE") & ~contacts.mobile_candidate.str.fullmatch(r"[6-9][0-9]{9}",na=False)].iterrows(): issue("customer_contacts","MOBILE_CONTACT_INVALID",r.contact_id,"contact_value",r.contact_value,detail="Mobile contact is not 10 digits beginning 6-9.")

    # Identity resolution: explicit vendor map first, then exact valid PAN; no fuzzy merges.
    cmap=dict(zip(cust.customer_id,cust.customer_id)); basis={k:"SOURCE_CUSTOMER_ID" for k in cmap}
    lmap=raw["legacy_id_map"]
    for _,r in lmap.iterrows():
        if r.pavanpur_customer_id in cmap and r.meridian_customer_id in cmap:
            cmap[r.pavanpur_customer_id]=r.meridian_customer_id; basis[r.pavanpur_customer_id]="VENDOR_LEGACY_MAP"
        else: issue("legacy_id_map","UNRESOLVED_ID_MAP",r.pavanpur_customer_id,detail="Mapped endpoint missing from customers; mapping retained for review.")
    valid=cust[cust.pan_valid]
    for pan,g in valid.groupby("clean_pan"):
        roots={cmap[x] for x in g.customer_id}
        if len(roots)>1:
            # Only collapse identical valid PAN records when their identity does not conflict with vendor map.
            canonical=sorted(roots)[0]
            for x in g.customer_id:
                if basis[x]=="SOURCE_CUSTOMER_ID": cmap[x]=canonical; basis[x]="EXACT_VALID_PAN"
    ids=pd.DataFrame({"customer_id":cust.customer_id,"resolved_borrower_id":cust.customer_id.map(cmap),"match_basis":cust.customer_id.map(basis)})
    save(ids,"customer_identity")
    cust_root=dict(zip(ids.customer_id,ids.resolved_borrower_id))

    # One canonical loan per loan_id, choose latest extract timestamp then record id; keep rejects logged.
    la=raw["loan_accounts"].copy(); la["_ts"]=pd.to_datetime(la.load_timestamp,errors="coerce"); la["_record"]=num(la.record_id)
    la=la.sort_values(["_ts","_record"],kind="stable"); dups=la[la.duplicated("loan_id",keep=False)]
    for lid,g in dups.groupby("loan_id"):
        keep=g.iloc[-1]
        for _,r in g.iloc[:-1].iterrows(): issue("loan_accounts","DUPLICATE_LOAN_VERSION",r.record_id,"loan_id",lid,keep.record_id,amount=float(num(r.outstanding_principal) or 0),detail="Canonical clean view uses latest load_timestamp, then greatest record_id. All versions retained in raw.")
    loans=la.drop_duplicates("loan_id",keep="last").copy()
    for c in ["sanction_amount","interest_rate","tenure","emi_amount","outstanding_principal"]: loans[c+"_num"]=num(loans[c])
    loans["borrower_id"]=loans.customer_id.map(cust_root).fillna(loans.customer_id)
    # Determine the currently servicing branch using source-system-specific branch code; exact code only.
    branch=raw["branches"].drop_duplicates(["source_system","branch_code"])
    branch_lookup={(r.source_system,r.branch_code):(r.merged_into_ifsc if r.branch_status=="Closed" and r.merged_into_ifsc else r.ifsc) for _,r in branch.iterrows()}
    loans["branch_ifsc"]=[branch_lookup.get((r.source_system,r.branch_code),"") for _,r in loans.iterrows()]
    prod=raw["products"]; product_name=dict(zip(prod.product_name,prod.product_code)); product_name.update(dict(zip(prod.product_code,prod.product_code)))
    loans["product_code"]=loans["product"].map(product_name).fillna("")
    product_rules=prod.set_index("product_code")
    for _,r in loans.iterrows():
        if r.product_code in product_rules.index:
            rule=product_rules.loc[r.product_code]
            if pd.notna(r.tenure_num) and r.tenure_num>float(rule.max_tenure_months): issue("loan_accounts","TENURE_ABOVE_PRODUCT_MAX",r.loan_id,"tenure",str(r.tenure_num),str(rule.max_tenure_months),r.sanction_amount_num,detail="Supplied product master maximum tenure.")
            if pd.notna(r.interest_rate_num) and not (float(rule.min_rate)<=r.interest_rate_num<=float(rule.max_rate)): issue("loan_accounts","RATE_OUTSIDE_PRODUCT_RANGE",r.loan_id,"interest_rate",str(r.interest_rate_num),f"{rule.min_rate}-{rule.max_rate}",r.sanction_amount_num,detail="Supplied product master annual interest-rate bounds.")
    for _,r in loans[loans.branch_ifsc.eq("")].iterrows(): issue("loan_accounts","BRANCH_NOT_RESOLVED",r.loan_id,"branch_code",r.branch_code,detail="No exact source-system branch code mapping; no branch fabricated.")
    for _,r in loans[loans.product_code.eq("")].iterrows(): issue("loan_accounts","PRODUCT_NOT_RESOLVED",r.loan_id,"product",r.product,detail="No exact product mapping; no product fabricated.")

    # Loan term and disbursement checks.
    dis=raw["disbursements"].copy(); dis["amount_num"]=num(dis.amount); dis_tot=dis.groupby("loan_id").amount_num.sum()
    loans["disbursed_amount"]=loans.loan_id.map(dis_tot).fillna(0)
    loans["disbursement_variance"]=loans.disbursed_amount-loans.sanction_amount_num
    emi_expected=[]
    for _,r in loans.iterrows():
        p=r.sanction_amount_num; annual=r.interest_rate_num; n=r.tenure_num
        if pd.isna(p) or pd.isna(annual) or pd.isna(n) or n<=0: emi_expected.append(np.nan)
        else:
            mr=annual/1200; emi_expected.append(p/n if mr==0 else p*mr*(1+mr)**n/((1+mr)**n-1))
    loans["emi_calculated"]=emi_expected; loans["emi_variance"]=loans.emi_amount_num-loans.emi_calculated
    for _,r in loans.iterrows():
        if pd.notna(r.disbursement_variance) and abs(r.disbursement_variance)>0.01: issue("loan_accounts","DISBURSEMENT_VS_SANCTION",r.loan_id,"sanction_amount",r.sanction_amount,str(r.disbursed_amount),r.disbursement_variance,detail="Aggregate payouts compared with sanctioned amount; both directions flagged.")
        if pd.notna(r.emi_variance) and abs(r.emi_variance)>1: issue("loan_accounts","EMI_FORMULA_VARIANCE",r.loan_id,"emi_amount",r.emi_amount,str(round(r.emi_calculated,2)),r.emi_variance,detail="PMT formula; monthly rate=annual rate/1200; tolerance ₹1.")
    # Collateral coverage and gold LTV limits from Stage 1 brief.
    coll=raw["collateral"].copy(); coll["valuation_num"]=num(coll.valuation_amount); coll_by=coll.groupby("loan_id").valuation_num.sum()
    gold=coll[coll.collateral_type.str.contains("gold",case=False,na=False)].groupby("loan_id").valuation_num.sum()
    loans["collateral_value"]=loans.loan_id.map(coll_by).fillna(0); loans["gold_value"]=loans.loan_id.map(gold).fillna(0)
    for _,r in loans[loans.product_code.eq("GL")].iterrows():
        if pd.isna(r.sanction_amount_num):
            issue("loan_accounts","GOLD_LTV_UNTESTABLE",r.loan_id,"sanction_amount",detail="Missing/invalid sanction prevents LTV threshold selection.")
            continue
        threshold=0.85 if r.sanction_amount_num<=250000 else (0.80 if r.sanction_amount_num<=500000 else 0.75)
        max_loan=r.gold_value*threshold
        if r.sanction_amount_num>max_loan: issue("loan_accounts","GOLD_LTV_EXCEEDANCE",r.loan_id,"sanction_amount",r.sanction_amount,str(max_loan),r.sanction_amount_num-max_loan,detail=f"Limit {threshold:.0%} × gold collateral valuation; threshold band based on sanction amount.")
    # Age, first EMI date and tenure vs product rules.
    customers_by=cust.set_index("customer_id")
    # Source includes ISO and US-style dates. pandas dayfirst=True misreads ISO YYYY-MM-DD.
    dis["_date"]=pd.to_datetime(dis["disbursement_date"],errors="coerce",format="mixed",dayfirst=False)
    first_dis_by=dis.groupby("loan_id")._date.min()
    for _,r in loans.iterrows():
        c=customers_by.loc[r.customer_id] if r.customer_id in customers_by.index else None
        dob=pd.to_datetime(c.date_of_birth,errors="coerce",format="mixed",dayfirst=False) if c is not None else pd.NaT
        sanction_dt=pd.to_datetime(r.sanction_date,errors="coerce",format="mixed",dayfirst=False)
        end=sanction_dt+pd.DateOffset(months=int(r.tenure_num)) if pd.notna(r.tenure_num) and pd.notna(sanction_dt) else pd.NaT
        if pd.notna(dob) and pd.notna(end) and ((end-dob).days/365.2425)>70: issue("loan_accounts","AGE_AT_MATURITY_OVER_70",r.loan_id,"date_of_birth",str(c.date_of_birth),str(end.date()),r.sanction_amount_num,detail="Borrower age at contractual maturity exceeds 70.")
        first=pd.to_datetime(r.first_emi_date,errors="coerce",format="mixed",dayfirst=False); first_dis=first_dis_by.get(r.loan_id,pd.NaT)
        if pd.notna(first) and pd.notna(first_dis) and first<first_dis: issue("loan_accounts","EMI_BEFORE_DISBURSEMENT",r.loan_id,"first_emi_date",str(first.date()),str(first_dis.date()),detail="First EMI predates earliest payout.")
    # Lending authority using supplied Stage 3 matrix.
    matrix=load_workbook(ROOT/"delegation_matrix.xlsx",data_only=True)["Limits"]
    vals=list(matrix.values); hdr=vals[4]; limits={row[0]:dict(zip(hdr[1:],row[1:])) for row in vals[5:] if row[0]}
    off=raw["officers"].set_index("officer_id"); loans["officer_grade"]=[off.loc[x,"grade"] if x in off.index else "" for x in loans.sanctioning_officer_id]
    loans["delegation_limit"]=[limits.get(g,{}).get(p,np.nan) for g,p in zip(loans.officer_grade,loans.product_code)]
    loans["delegation_excess"]=loans.sanction_amount_num-num(loans.delegation_limit)
    # DPD FIFO and collection allocation; successful cash payments count, reversals cancel named payment only.
    schedule=raw["emi_schedule"].copy(); schedule["due_date_dt"]=pd.to_datetime(schedule.due_date,errors="coerce",format="mixed",dayfirst=False); schedule["emi_num"]=num(schedule.emi_due)
    component_delta=num(schedule.emi_due)-num(schedule.principal_component)-num(schedule.interest_component)
    for ix in schedule.index[component_delta.abs()>0.01]: issue("emi_schedule","EMI_COMPONENTS_DO_NOT_SUM",f"{schedule.at[ix,'loan_id']}|{schedule.at[ix,'instalment_no']}","emi_due",schedule.at[ix,"emi_due"],str(float(num(schedule.at[ix,"principal_component"])+num(schedule.at[ix,"interest_component"]))),component_delta.at[ix],detail="Principal plus interest components should equal scheduled EMI within one paisa.")
    pay=raw["repayments"].copy(); pay["payment_date_dt"]=pd.to_datetime(pay.payment_date,errors="coerce",format="mixed",dayfirst=False); pay["amount_num"]=num(pay.amount)
    reversal_dates=pay[pay.payment_status.eq("REVERSED")].groupby("reversal_of").payment_date_dt.min()
    payment_ids=set(pay.payment_id)
    for _,r in pay[(pay.payment_status=="REVERSED") & ~pay.reversal_of.isin(payment_ids)].iterrows(): issue("repayments","REVERSAL_REFERENCE_MISSING",r.payment_id,"reversal_of",r.reversal_of,detail="Reversal reference does not resolve to a payment_id.")
    success=pay[pay.payment_status=="SUCCESS"].copy()
    pay_groups={lid:g.sort_values("payment_date_dt") for lid,g in success.groupby("loan_id",sort=False)}
    # Each month-end result is loan DPD before borrower NPA contagion, plus both original report comparisons.
    dpd_rows=[]; month_collection={};
    for asof in ASOF:
        for lid,sg in schedule[schedule.due_date_dt.le(asof)].groupby("loan_id",sort=False):
            dues=sg.sort_values(["due_date_dt","instalment_no"]).to_dict("records")
            pg=pay_groups.get(lid)
            if pg is not None:
                eligible=pg[pg.payment_date_dt.le(asof)].copy(); reversed_at=eligible.payment_id.map(reversal_dates)
                eligible=eligible[reversed_at.isna()|reversed_at.gt(asof)]; cash=float(eligible.amount_num.sum())
            else: cash=0.0
            left=float(cash); oldest=None
            for row in dues:
                due=max(float(row["emi_num"]),0)
                paid=min(left,due); left-=paid
                unpaid=due-paid
                if unpaid>0.005 and oldest is None: oldest=row["due_date_dt"]
            dpd=max(0,(asof-oldest).days+1) if oldest is not None else 0
            category="Standard" if dpd==0 else ("SMA-0" if dpd<=30 else "SMA-1" if dpd<=60 else "SMA-2" if dpd<=90 else "NPA")
            dpd_rows.append(dict(loan_id=lid,as_of=asof.date(),dpd=dpd,asset_category=category,oldest_unpaid_due=oldest.date() if oldest is not None else "",scheduled_due=float(sg.emi_num.sum()),eligible_success_payments=float(cash)))
        # Include all reported loans. No due installment by cutoff is current; no schedule at
        # all is unclassified and logged rather than silently treated as current.
        known=set(x["loan_id"] for x in dpd_rows if x["as_of"]==asof.date())
        universe=set(loans.loan_id)|set(raw["cbs_extract_oct2026"].loan_id)
        schedule_loans=set(schedule.loan_id)
        for lid in universe-known:
            future=schedule[(schedule.loan_id==lid)&schedule.due_date_dt.gt(asof)]
            has_schedule=lid in schedule_loans
            cat="Standard" if not future.empty else ("UNCLASSIFIED" if not has_schedule else "Standard")
            if not has_schedule:
                issue("emi_schedule","MISSING_EMI_SCHEDULE",lid,"loan_id",detail=f"No installment rows; DPD at {asof.date()} cannot be derived.")
            dpd_rows.append(dict(loan_id=lid,as_of=asof.date(),dpd=0,asset_category=cat,oldest_unpaid_due="",scheduled_due=0.0,eligible_success_payments=0.0))
    dpd=pd.DataFrame(dpd_rows)
    # Borrower contagion: if any loan in the group is NPA, all loans in group are NPA.
    dpd=dpd.merge(loans[["loan_id","borrower_id","outstanding_principal_num","branch_ifsc","product_code","source_system","sourcing_channel"]],on="loan_id",how="left")
    finance_customer_map=dict(zip(raw["finance_npa_oct2026"].loan_id,raw["finance_npa_oct2026"].customer_id))
    missing_borrower=dpd.borrower_id.isna()|dpd.borrower_id.eq("")
    dpd.loc[missing_borrower,"borrower_id"]=dpd.loc[missing_borrower,"loan_id"].map(finance_customer_map).map(cust_root)
    for dt in ASOF:
        mask=dpd.as_of==dt.date(); npa_borrowers=set(dpd.loc[mask&dpd.asset_category.eq("NPA"),"borrower_id"])
        contag=mask&dpd.borrower_id.isin(npa_borrowers)&~dpd.asset_category.eq("NPA")
        dpd.loc[contag,"asset_category"]="NPA"
        dpd.loc[contag,"borrower_npa_contagion"]="Y"
    dpd["borrower_npa_contagion"]=dpd.get("borrower_npa_contagion",pd.Series("N",index=dpd.index)).fillna("N")
    save(dpd,"loan_dpd_sep_oct")

    # October loan book and true NPA; compare with Finance/Risk loan-by-loan records.
    octdp=dpd[dpd.as_of==ASOF[1].date()].copy(); octdp=octdp.merge(loans[["loan_id","customer_id","branch_code","branch_ifsc","product_code","borrower_id","sanction_amount_num","disbursed_amount","emi_amount_num","source_system","sourcing_channel","officer_grade","delegation_limit","delegation_excess","collateral_value","gold_value"]],on=["loan_id","branch_ifsc","product_code","borrower_id","source_system","sourcing_channel"],how="left",suffixes=("","_loan"))
    finance=raw["finance_npa_oct2026"].copy(); risk=raw["risk_npa_oct2026"].copy()
    recon=octdp[["loan_id","borrower_id","customer_id","branch_code","branch_ifsc","product_code","source_system","sourcing_channel","outstanding_principal_num","dpd","asset_category","sanction_amount_num","disbursed_amount","emi_amount_num","officer_grade","delegation_limit","delegation_excess","collateral_value","gold_value"]].copy()
    snap=raw["cbs_extract_oct2026"].copy(); snap["cbs_balance"]=num(snap.outstanding_principal)
    recon=recon.merge(snap[["loan_id","branch_code","product_code","cbs_balance"]],on="loan_id",how="outer",suffixes=("","_cbs"))
    recon["branch_code"]=recon.branch_code.fillna(recon.branch_code_cbs)
    recon["product_code"]=recon.product_code.fillna(recon.product_code_cbs)
    recon["outstanding_principal_num"]=recon.cbs_balance.combine_first(recon.outstanding_principal_num)
    # For two absent account rows, borrower identity can be sourced from the Finance/Risk listing,
    # with that lineage retained; missing terms remain blank and auditable.
    recon=recon.merge(finance[["loan_id","customer_id","asset_class","outstanding_principal"]].rename(columns={"customer_id":"finance_customer_id","asset_class":"finance_class","outstanding_principal":"finance_balance"}),on="loan_id",how="left")
    recon["customer_id"]=recon.customer_id.fillna(recon.finance_customer_id)
    recon["borrower_id"]=recon.borrower_id.fillna(recon.customer_id.map(cust_root))
    recon=recon.merge(risk[["loan_id","asset_class","outstanding_principal","dpd"]].rename(columns={"asset_class":"risk_class","outstanding_principal":"risk_balance","dpd":"risk_dpd"}),on="loan_id",how="left")
    npa_borrower_ids=set(recon.loc[recon.asset_category.eq("NPA"),"borrower_id"].dropna())
    recon.loc[recon.borrower_id.isin(npa_borrower_ids),"asset_category"]="NPA"
    recon["dpd_difference_vs_risk"]=recon.dpd-num(recon.risk_dpd)
    recon["dpd_matches_risk"]=recon.dpd_difference_vs_risk.eq(0)
    recon["true_npa_rupees"]=np.where(recon.asset_category.eq("NPA"),recon.outstanding_principal_num,0)
    recon["finance_npa_rupees"]=np.where(recon.finance_class.eq("NPA"),num(recon.finance_balance),0)
    recon["risk_npa_rupees"]=np.where(recon.risk_class.eq("NPA"),num(recon.risk_balance),0)
    recon["true_minus_finance_rupees"]=recon.true_npa_rupees-recon.finance_npa_rupees
    recon["true_minus_risk_rupees"]=recon.true_npa_rupees-recon.risk_npa_rupees
    save(recon,"finance_risk_true_reconciliation")
    total=float(recon.outstanding_principal_num.sum()); true=float(recon.true_npa_rupees.sum())
    metrics=[]
    for label,col in [("True reconstructed", "true_npa_rupees"),("Finance reported","finance_npa_rupees"),("Risk reported","risk_npa_rupees")]:
        n=float(recon[col].sum()); metrics.append(dict(measure=label,npa_rupees=n,total_book_rupees=total,npa_ratio=n/total if total else 0,loan_count=int((recon[col]>0).sum())))
    save(pd.DataFrame(metrics),"npa_summary")
    # Reconcile every independent balance-bearing extract to the manifest-matched CBS base.
    cbs_total=float(num(raw["cbs_extract_oct2026"].outstanding_principal).sum())
    balance_sources=[]
    for nm in ["loan_accounts","cbs_extract_oct2026","dw_snapshot_oct2026","finance_npa_oct2026","risk_npa_oct2026"]:
        frame=raw[nm]; amount=num(frame.outstanding_principal)
        balance_sources.append(dict(source=nm,source_rows=len(frame),distinct_loan_ids=frame.loan_id.nunique(),reported_balance_rupees=float(amount.sum()),difference_vs_cbs_rupees=float(amount.sum()-cbs_total)))
    save(pd.DataFrame(balance_sources),"balance_source_reconciliation")
    # Difference drivers by department class and reconstructed category.
    save(recon.groupby(["finance_class","asset_category"],dropna=False).agg(loan_count=("loan_id","size"),true_npa_rupees=("true_npa_rupees","sum"),finance_npa_rupees=("finance_npa_rupees","sum"),variance_rupees=("true_minus_finance_rupees","sum")).reset_index(),"finance_reconciliation_bridge")
    save(recon.groupby(["risk_class","asset_category"],dropna=False).agg(loan_count=("loan_id","size"),true_npa_rupees=("true_npa_rupees","sum"),risk_npa_rupees=("risk_npa_rupees","sum"),variance_rupees=("true_minus_risk_rupees","sum")).reset_index(),"risk_reconciliation_bridge")
    save(recon[["loan_id","dpd","risk_dpd","dpd_difference_vs_risk","dpd_matches_risk","asset_category","risk_class","outstanding_principal_num"]],"dpd_risk_reconciliation")
    save(recon.groupby(["asset_category","risk_class"],dropna=False).agg(loan_count=("loan_id","size"),balance_rupees=("outstanding_principal_num","sum"),calculated_npa_rupees=("true_npa_rupees","sum"),risk_npa_rupees=("risk_npa_rupees","sum")).reset_index(),"dpd_classification_bridge")

    # Risk concentrations and watchlist, supported by actual classified loans/balances.
    for dims,filename in [(["branch_ifsc"],"branch_npa"),(["product_code"],"product_npa"),(["source_system"],"source_bank_npa"),(["sourcing_channel"],"sourcing_channel_npa")]:
        g=recon.groupby(dims,dropna=False).agg(loan_count=("loan_id","size"),book_rupees=("outstanding_principal_num","sum"),npa_rupees=("true_npa_rupees","sum")).reset_index(); g["npa_ratio"]=g.npa_rupees/g.book_rupees.replace(0,np.nan); save(g,filename)
    # Deterministic 25-person allocation: Hamilton largest-remainder proportional to true NPA rupees.
    # This is a transparent starting allocation, to be reviewed against field capacity and collections.
    alloc=recon.groupby("branch_ifsc").agg(npa_rupees=("true_npa_rupees","sum"),book_rupees=("outstanding_principal_num","sum"),npa_loans=("true_npa_rupees",lambda s:int((s>0).sum()))).reset_index()
    alloc=alloc[alloc.npa_rupees>0].copy(); alloc["share"]=alloc.npa_rupees/alloc.npa_rupees.sum(); alloc["quota"]=alloc.share*25; alloc["officers"]=np.floor(alloc.quota).astype(int); remaining=25-int(alloc.officers.sum())
    if remaining>0: alloc.loc[alloc.quota.sub(alloc.officers).sort_values(ascending=False).index[:remaining],"officers"]+=1
    branch_names=dict(zip(branch.ifsc,branch.branch_name)); alloc["branch_name"]=alloc.branch_ifsc.map(branch_names).fillna(""); alloc["collection_efficiency_6m"]=""
    alloc=alloc.sort_values(["officers","npa_rupees"],ascending=False); save(alloc[["branch_ifsc","branch_name","officers","npa_rupees","npa_loans","book_rupees","share"]],"recovery_officer_allocation")
    breaches=recon[recon.delegation_excess>0].groupby("branch_ifsc").agg(breach_loans=("loan_id","nunique"),sanction_rupees=("sanction_amount_num","sum"),excess_rupees=("delegation_excess","sum")).reset_index()
    authority=raw["branches"][["ifsc","branch_name","branch_status"]].rename(columns={"ifsc":"branch_ifsc"}).merge(breaches,on="branch_ifsc",how="left").fillna({"breach_loans":0,"sanction_rupees":0,"excess_rupees":0})
    authority["recommended_control"] = np.where(authority.breach_loans.gt(0),"Dual approval pending file review","Routine delegated approval")
    save(authority,"branch_approval_recommendation")
    # Compare month-end originations and sourcing channels using loan incidence and Wilson intervals.
    first_disb=dis.assign(_dt=pd.to_datetime(dis.disbursement_date,errors="coerce",format="mixed",dayfirst=False)).groupby("loan_id")._dt.min()
    recon["first_disbursement_date"]=recon.loan_id.map(first_disb)
    recon["last_day_disbursement"]=np.where(recon.first_disbursement_date.dt.day.ge(26),"Y","N")
    def wilson(k,n):
        if n==0: return (np.nan,np.nan)
        z=1.96; p=k/n; den=1+z*z/n; center=(p+z*z/(2*n))/den; half=z*math.sqrt((p*(1-p)+z*z/(4*n))/n)/den
        return center-half,center+half
    claim_rows=[]
    for axis in ["last_day_disbursement","sourcing_channel"]:
        for label,g in recon.groupby(axis,dropna=False):
            k=int(g.asset_category.eq("NPA").sum()); n=len(g); lo,hi=wilson(k,n)
            claim_rows.append(dict(test=axis,group=str(label),loan_count=n,npa_loan_count=k,npa_loan_rate=k/n if n else np.nan,wilson_95_low=lo,wilson_95_high=hi,npa_balance_rupees=float(g.true_npa_rupees.sum()),book_balance_rupees=float(g.outstanding_principal_num.sum()),npa_balance_ratio=float(g.true_npa_rupees.sum()/g.outstanding_principal_num.sum()) if g.outstanding_principal_num.sum() else np.nan,interpretation="Observational; cohort mix and loan age can confound comparison."))
    save(pd.DataFrame(claim_rows),"sourcing_claim_test")
    save(recon[(recon.asset_category.isin(["SMA-2","NPA"])) | (recon.delegation_excess>0)].sort_values(["asset_category","outstanding_principal_num"],ascending=[True,False]),"high_risk_watchlist")
    save(recon[recon.delegation_excess>0][["loan_id","borrower_id","branch_ifsc","product_code","customer_id","officer_grade","sanction_amount_num","delegation_limit","delegation_excess","asset_category","true_npa_rupees"]],"delegation_breaches")

    # Collection efficiency follows the case's oldest-due-first payment rule. Successful
    # payments are allocated to installments, and monthly numerator is allocated cash.
    months=pd.period_range("2026-05","2026-10",freq="M"); branch_map=dict(zip(loans.loan_id,loans.branch_ifsc)); colrows=[]
    loan_meta=loans.set_index("loan_id")[["product_code","source_system","sourcing_channel"]].to_dict("index")
    region_map=dict(zip(branch.ifsc,branch.region_id))
    for lid,sg in schedule[schedule.due_date_dt.le(pd.Timestamp("2026-10-31"))].groupby("loan_id"):
        due_rows=sg.sort_values(["due_date_dt","instalment_no"])
        pg=pay_groups.get(lid); alloc={str(m):0.0 for m in months}
        if pg is not None:
            due_list=[[float(r.emi_num),str(r.due_date_dt.to_period("M"))] for r in due_rows.itertuples()]
            di=0; remaining=due_list[0][0] if due_list else 0.0
            def apply_cash(cash):
                nonlocal di,remaining
                while cash>0.005 and di<len(due_list):
                    if remaining<=0.005:
                        di+=1
                        if di<len(due_list): remaining=due_list[di][0]
                        continue
                    paid=min(cash,remaining); cash-=paid; remaining-=paid
                    if due_list[di][1] in alloc: alloc[due_list[di][1]]+=paid
            prior_cash=pg[pg.payment_date_dt.lt(pd.Timestamp("2026-05-01"))].copy()
            prior_rev=prior_cash.payment_id.map(reversal_dates); prior_cash=prior_cash[prior_rev.isna()|prior_rev.gt(pd.Timestamp("2026-04-30"))]
            for prior in prior_cash.itertuples(): apply_cash(float(prior.amount_num))
            month_cash=pg[pg.payment_date_dt.between(pd.Timestamp("2026-05-01"),pd.Timestamp("2026-10-31"))].copy()
            reversed_at=month_cash.payment_id.map(reversal_dates); month_cash=month_cash[reversed_at.isna()|reversed_at.gt(pd.Timestamp("2026-10-31"))]
            for pr in month_cash.itertuples(): apply_cash(float(pr.amount_num))
        for month in months:
            mg=due_rows[due_rows.due_date_dt.dt.to_period("M")==month]
            if mg.empty: continue
            due=float(mg.emi_num.sum()); paid=alloc[str(month)]
            meta=loan_meta.get(lid,{})
            colrows.append(dict(loan_id=lid,branch_ifsc=branch_map.get(lid,""),region_id=region_map.get(branch_map.get(lid,""),"UNMAPPED"),product_code=meta.get("product_code",""),source_system=meta.get("source_system",""),sourcing_channel=meta.get("sourcing_channel",""),month=str(month),due_rupees=due,collected_cash_rupees=paid))
    monthly=pd.DataFrame(colrows)
    save(monthly,"collection_efficiency_detail")
    if not monthly.empty:
        branch_month=monthly.groupby(["branch_ifsc","month"]).agg(due_rupees=("due_rupees","sum"),collected_cash_rupees=("collected_cash_rupees","sum")).reset_index()
        branch_month["collection_efficiency"]=branch_month.collected_cash_rupees/branch_month.due_rupees.replace(0,np.nan)
    else: branch_month=pd.DataFrame(columns=["branch_ifsc","month","due_rupees","collected_cash_rupees","collection_efficiency"])
    save(branch_month,"branch_collection_efficiency")
    # Age/source/channel cohort measures.
    sanction_dates=pd.to_datetime(loans.sanction_date,errors="coerce",format="mixed",dayfirst=False)
    loans["age_months_at_oct"]=[max(0,(ASOF[1].year-d.year)*12+ASOF[1].month-d.month) if pd.notna(d) else np.nan for d in sanction_dates]
    coh=recon.merge(loans[["loan_id","age_months_at_oct"]],on="loan_id",how="left"); coh["age_band"]=pd.cut(coh.age_months_at_oct,[-1,6,12,24,60,120,10000],labels=["0-6m","7-12m","13-24m","25-60m","61-120m","120m+"])
    save(coh.groupby("age_band",observed=False).agg(loan_count=("loan_id","size"),book_rupees=("outstanding_principal_num","sum"),npa_rupees=("true_npa_rupees","sum")).assign(npa_ratio=lambda x:x.npa_rupees/x.book_rupees.replace(0,np.nan)).reset_index(),"loan_age_performance")

    # Month-end book bridge: infer September from October CBS balance plus October scheduled principal actually collected.
    # This approximation is clearly labelled because no September principal snapshot is included in source delivery.
    oct_pr= schedule[(schedule.due_date_dt.dt.to_period("M")==pd.Period("2026-10"))].copy()
    oct_pr["principal_num"]=num(oct_pr.principal_component)
    oct_emi_total=oct_pr.groupby("loan_id").emi_num.sum(); oct_prin_total=oct_pr.groupby("loan_id").principal_num.sum()
    oct_success=success[success.payment_date_dt.between(pd.Timestamp("2026-10-01"),pd.Timestamp("2026-10-31"))].copy()
    reversed_at=oct_success.payment_id.map(reversal_dates); oct_success=oct_success[reversed_at.isna()|reversed_at.gt(pd.Timestamp("2026-10-31"))].groupby("loan_id").amount_num.sum()
    oct_principal_share=(oct_prin_total/oct_emi_total.replace(0,np.nan)).fillna(0)
    oct_principal_paid_est=np.minimum(oct_success,oct_emi_total).fillna(0)*oct_principal_share
    first_disb=dis.assign(_dt=pd.to_datetime(dis.disbursement_date,errors="coerce",format="mixed",dayfirst=False)).groupby("loan_id")._dt.min()
    snapshot_move=raw["cbs_extract_oct2026"][["loan_id","branch_code","product_code","outstanding_principal"]].copy()
    snapshot_move["oct31_balance"]=num(snapshot_move.outstanding_principal)
    snapshot_move=snapshot_move.merge(loans[["loan_id","branch_ifsc","source_system","sourcing_channel","disbursed_amount"]],on="loan_id",how="left")
    snapshot_move["region_id"]=snapshot_move.branch_ifsc.map(region_map).fillna("UNMAPPED")
    snapshot_move["october_principal_paid_estimate"]=snapshot_move.loan_id.map(oct_principal_paid_est).fillna(0)
    snapshot_move["first_disbursement_date"]=snapshot_move.loan_id.map(first_disb)
    snapshot_move["sep30_estimated_balance"]=np.where(snapshot_move.first_disbursement_date.gt(pd.Timestamp("2026-09-30")),0,snapshot_move.oct31_balance+snapshot_move.october_principal_paid_estimate)
    snapshot_move["balance_change"]=snapshot_move.oct31_balance-snapshot_move.sep30_estimated_balance
    snapshot_move["october_disbursements"]=snapshot_move.loan_id.map(dis[dis._date.between(pd.Timestamp("2026-10-01"),pd.Timestamp("2026-10-31"))].assign(_amount=num(dis.amount)).groupby("loan_id")._amount.sum()).fillna(0)
    save(snapshot_move[["loan_id","branch_ifsc","region_id","product_code","source_system","sourcing_channel","first_disbursement_date","october_principal_paid_estimate","sep30_estimated_balance","oct31_balance","balance_change","october_disbursements"]],"loan_book_movement_detail")
    movement=snapshot_move.groupby("source_system",dropna=False).agg(sep30_estimated_balance=("sep30_estimated_balance","sum"),oct31_balance=("oct31_balance","sum"),oct_disbursements=("october_disbursements","sum"),loan_count=("loan_id","size")).reset_index()
    movement["balance_change"]=movement.oct31_balance-movement.sep30_estimated_balance; save(movement,"loan_book_movement")
    # Supplied branch FY27 target comparison; pace uses elapsed calendar days in the financial year.
    target_sheet=load_workbook(ROOT/"branch_targets.xlsx",data_only=True)["Targets"]
    target_rows=list(target_sheet.values); target_head=target_rows[4]
    targets=pd.DataFrame(target_rows[5:],columns=target_head).dropna(subset=["ifsc"])
    dis_for_targets=dis.copy(); dis_for_targets["_date"]=pd.to_datetime(dis_for_targets.disbursement_date,errors="coerce",format="mixed",dayfirst=False); dis_for_targets["_amount"]=num(dis_for_targets.amount)
    current_branch=dict(zip(loans.loan_id,loans.branch_ifsc)); dis_for_targets["branch_ifsc"]=dis_for_targets.loan_id.map(current_branch)
    fy=dis_for_targets[dis_for_targets._date.between(pd.Timestamp("2026-04-01"),pd.Timestamp("2026-10-31"))].groupby("branch_ifsc")._amount.sum()
    target_perf=targets.rename(columns={"fy27_disbursal_target":"annual_target_rupees"}).copy(); target_perf["actual_disbursed_to_oct31"]=target_perf.ifsc.map(fy).fillna(0); target_perf["elapsed_fy_fraction"]=214/365; target_perf["target_paced_to_oct31"]=target_perf.annual_target_rupees*target_perf.elapsed_fy_fraction; target_perf["pace_variance_rupees"]=target_perf.actual_disbursed_to_oct31-target_perf.target_paced_to_oct31; target_perf["annual_target_attainment"]=target_perf.actual_disbursed_to_oct31/target_perf.annual_target_rupees
    save(target_perf,"branch_target_performance")

    # Provision model with workbook reference rates; no fabricated rate values.
    ref=load_workbook(ROOT/"rbi_norms_reference.xlsx",data_only=True); prov=list(ref["Provisioning"].values); phead=prov[4]; rates={r[0]:dict(zip(phead[1:],r[1:])) for r in prov[5:] if r[0]}
    products_sec=dict(zip(prod.product_code,prod.secured_flag))
    prov_df=recon.copy(); prov_df["secured_flag"]=prov_df.product_code.map(products_sec).fillna("N")
    prov_df["provision_rate"]=[rates.get(c,{}).get("secured_rate" if s=="Y" else "unsecured_rate",0) for c,s in zip(prov_df.asset_category,prov_df.secured_flag)]
    prov_df["provision_rupees"]=prov_df.outstanding_principal_num*prov_df.provision_rate
    save(prov_df[["loan_id","branch_ifsc","product_code","source_system","sourcing_channel","asset_category","outstanding_principal_num","secured_flag","provision_rate","provision_rupees"]],"provisioning_detail")
    save(prov_df.groupby("branch_ifsc").agg(book_rupees=("outstanding_principal_num","sum"),provision_rupees=("provision_rupees","sum")).reset_index(),"branch_provisioning")

    # Collateral, FK-like business links, validations recorded in complete exception ledger.
    loan_ids=set(loans.loan_id); customer_ids=set(cust.customer_id); branch_ifs=set(raw["branches"].ifsc); officer_ids=set(raw["officers"].officer_id)
    for t,col,valid in [("customer_contacts","customer_id",customer_ids),("disbursements","loan_id",loan_ids),("collateral","loan_id",loan_ids),("emi_schedule","loan_id",loan_ids),("repayments","loan_id",loan_ids),("nach_mandates","loan_id",loan_ids),("finance_npa_oct2026","loan_id",loan_ids),("risk_npa_oct2026","loan_id",loan_ids)]:
        for v in set(raw[t][col])-valid-{""}: issue(t,"ORPHAN_BUSINESS_LINK",str(v),col,v,detail="Raw business link has no parent key; source row remains preserved.")
    # Delegation output and all exception rows saved.
    for _,r in loans[loans.delegation_excess>0].iterrows(): issue("loan_accounts","DELEGATION_LIMIT_EXCEEDED",r.loan_id,"sanction_amount",r.sanction_amount,str(r.delegation_limit),r.delegation_excess,detail=f"Grade {r.officer_grade}, product {r.product_code} limit from delegation_matrix.xlsx.")
    # Data quality exception log is event-level and correction-aware.
    dq=pd.DataFrame(exc,columns=["table","rule","record_key","field","source_value","corrected_value","rupees","severity","detail"])
    save(dq,"data_quality_log")
    save(dq[dq.severity.eq("INFO")],"data_correction_ledger")
    # Full tidy canonical loan table for reusable Stage 2/3 views.
    save(loans.drop(columns=["_ts","_record"],errors="ignore"),"clean_loan_book")
    # One concise machine-readable run summary.
    summary={"run_utc":datetime.utcnow().isoformat(timespec="seconds"),"raw_tables":len(raw),"exception_count":len(dq),"manifest_pass_count":int((pd.DataFrame(rec).status=="PASS").sum()),"manifest_file_count":len(rec),"loans_canonical":int(len(loans)),"borrower_ids":int(ids.resolved_borrower_id.nunique()),"true_npa_ratio":true/total if total else 0,"true_npa_rupees":true,"gross_loan_book_rupees":total,"warehouse_differences":len(wh),"notes":["No raw source files are altered.","September loan balance is an estimate because the delivery has no September principal snapshot.","Fuzzy customer matching is deliberately not performed."]}
    (OUT/"run_summary.json").write_text(json.dumps(summary,indent=2,default=str),encoding="utf-8")
    print(json.dumps(summary,indent=2,default=str))

if __name__=="__main__": main()
