"""Generate the Ekatra Excel model, PDFs, presentation and demo materials."""
from pathlib import Path
import json, shutil, textwrap
import re
import pandas as pd
import numpy as np
import xlsxwriter
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.units import mm
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image, ImageDraw, ImageFont
from reportlab.pdfgen import canvas as pdfcanvas

ROOT=Path(__file__).resolve().parents[1]; OUT=ROOT/"outputs"; SUB=ROOT/"submission"; DOC=ROOT/"docs"
NAVY="#123047"; TEAL="#00A6A6"; BLUE="#378ADD"; AMBER="#EF9F27"; RED="#D85A30"; GREEN="#639922"; MUTED="#627D98"

def df(name): return pd.read_csv(OUT/f"{name}.csv")
def money(v): return f"₹{v/1e7:,.2f} cr"
def pct(v): return f"{v*100:.2f}%"
def clean_val(v):
    if pd.isna(v): return None
    if isinstance(v,(np.integer,)): return int(v)
    if isinstance(v,(np.floating,)): return float(v)
    if hasattr(v,"item"): return v.item()
    return v

def create_workbook():
    recon=df("finance_risk_true_reconciliation")
    branches=pd.read_csv(ROOT/"branches.csv",dtype=str); products=pd.read_csv(ROOT/"products.csv",dtype=str)
    region=dict(zip(branches.ifsc,branches.region_id)); recon["region_id"]=recon.branch_ifsc.map(region).fillna("UNMAPPED")
    prov=df("provisioning_detail"); prov["region_id"]=prov.branch_ifsc.map(region).fillna("UNMAPPED")
    summary=df("npa_summary").set_index("measure")
    br=df("branch_npa").merge(branches[["ifsc","branch_name","region_id"]],left_on="branch_ifsc",right_on="ifsc",how="left")
    pr=df("branch_provisioning").merge(branches[["ifsc","branch_name","region_id"]],left_on="branch_ifsc",right_on="ifsc",how="left")
    prod_npa=df("product_npa").merge(products[["product_code","product_name"]],left_on="product_code",right_on="product_code",how="left")
    # Single workbook with filterable source tables; formula inputs are kept on Assumptions.
    path=SUB/"Project_Ekatra_CRO_Dashboard.xlsx"; wb=xlsxwriter.Workbook(path)
    wb.set_calc_mode("auto")
    wb.set_calc_mode("auto")
    wb.set_properties({"title":"Project Ekatra CRO Dashboard","subject":"Stage 3 four-panel risk dashboard","author":"Meridian Crest Bank"})
    f_title=wb.add_format({"bold":True,"font_size":19,"font_color":"white","bg_color":NAVY,"valign":"vcenter"})
    f_sub=wb.add_format({"font_color":MUTED,"italic":True})
    f_hdr=wb.add_format({"bold":True,"font_color":"white","bg_color":NAVY,"border":0,"text_wrap":True})
    f_card=wb.add_format({"bold":True,"font_size":17,"font_color":NAVY,"num_format":"₹#,##0.00,,.00\" cr\"","align":"center","valign":"vcenter","border":1,"border_color":"#D9E2EC"})
    f_card_pct=wb.add_format({"bold":True,"font_size":17,"font_color":RED,"num_format":"0.00%","align":"center","valign":"vcenter","border":1,"border_color":"#D9E2EC"})
    f_label=wb.add_format({"bold":True,"font_color":MUTED,"align":"center","valign":"vcenter","border":1,"border_color":"#D9E2EC"})
    f_filter=wb.add_format({"bold":True,"bg_color":"#EAF2F8","border":1,"border_color":"#9FB3C8"})
    f_money=wb.add_format({"num_format":"₹#,##0.00;[Red](₹#,##0.00);-"})
    f_pct=wb.add_format({"num_format":"0.00%"})
    f_input=wb.add_format({"bg_color":"#FFF2CC","border":1,"border_color":AMBER,"num_format":"0%"})

    def sheet(name, data, table_name, tabcolor=TEAL):
        ws=wb.add_worksheet(name); ws.set_tab_color(tabcolor); ws.freeze_panes(1,0)
        cols=list(data.columns)
        for j,c in enumerate(cols): ws.write(0,j,c,f_hdr)
        for i,row in enumerate(data.itertuples(index=False,name=None),start=1):
            for j,val in enumerate(row):
                v=clean_val(val)
                if v is None: ws.write_blank(i,j,None)
                elif isinstance(v,(int,float)): ws.write_number(i,j,v)
                else: ws.write(i,j,str(v))
        if len(data): ws.add_table(0,0,len(data),len(cols)-1,{"name":table_name,"style":"Table Style Medium 2","columns":[{"header":str(c)} for c in cols],"autofilter":True})
        ws.autofit(); ws.set_row(0,30)
        return ws

    # Core model support tables.
    for nm,data,tbl in [("ProvisionModel",prov,"ProvisionModel"),("ReconModel",recon,"ReconModel"),("BranchRisk",br,"BranchRisk"),("ProductRisk",prod_npa,"ProductRisk"),("Collections",df("branch_collection_efficiency"),"Collections"),("CollectionDetail",df("collection_efficiency_detail"),"CollectionDetail"),("Movement",df("loan_book_movement"),"Movement"),("MovementDetail",df("loan_book_movement_detail"),"MovementDetail"),("BranchTargets",df("branch_target_performance"),"BranchTargets"),("RecoveryAllocation",df("recovery_officer_allocation"),"RecoveryAllocation"),("BranchAuthority",df("branch_approval_recommendation"),"BranchAuthority"),("Authority",df("delegation_breaches"),"Authority"),("Watchlist",df("high_risk_watchlist"),"Watchlist"),("AgeCohorts",df("loan_age_performance"),"AgeCohorts")]: sheet(nm,data,tbl)
    assumptions=wb.add_worksheet("Assumptions"); assumptions.set_tab_color(AMBER); assumptions.write_row("A1",["Editable model assumption","Value","Definition"],f_hdr)
    assumptions.write("A2","SMA-2 balance stressed to NPA"); assumptions.write_number("B2",0.25,f_input); assumptions.write("C2","Change 0%–100%; applies incremental provisioning rate to SMA-2 balance.")
    assumptions.write("A3","NPA secured rate"); assumptions.write_number("B3",0.15,f_input); assumptions.write("C3","Supplied rbi_norms_reference.xlsx, Substandard NPA rate.")
    assumptions.write("A4","NPA unsecured rate"); assumptions.write_number("B4",0.25,f_input); assumptions.write("C4","Supplied rbi_norms_reference.xlsx, Substandard NPA rate.")
    assumptions.data_validation("B2",{"validate":"decimal","criteria":"between","minimum":0,"maximum":1,"input_title":"Stress share","input_message":"Enter a share between 0% and 100%."})
    assumptions.set_column("A:A",34); assumptions.set_column("B:B",18); assumptions.set_column("C:C",85)
    # Dashboard formulas are driven by selector cells and the workbook tables.
    ws=wb.add_worksheet("CRO Dashboard"); ws.activate(); ws.set_tab_color(NAVY); ws.hide_gridlines(2); ws.set_landscape(); ws.fit_to_pages(1,1); ws.set_paper(9); ws.set_margins(0.25,0.25,0.35,0.35)
    ws.merge_range("A1:N1","THE OCTOBER BOOK IS MATERIALLY WORSE THAN FINANCE REPORTS",f_title); ws.set_row(0,34)
    ws.merge_range("A2:N2","Meridian Crest Bank · Hubballi Zone · 31 October 2026 · Source: supplied loan, EMI, repayment and reference files",f_sub)
    # Excel validation list helper values (All + values) on assumptions.
    selects={"Region":["All"]+sorted(set(recon.region_id)-{"UNMAPPED"}),"Product":["All"]+sorted(set(recon.product_code.dropna().astype(str))),"Source bank":["All"]+sorted(set(recon.source_system.dropna().astype(str))),"Channel":["All"]+sorted(set(recon.sourcing_channel.dropna().astype(str)))}
    listcols={}
    for j,(label,vals) in enumerate(selects.items(),start=4):
        col=xlsxwriter.utility.xl_col_to_name(j); assumptions.write(0,j,label,f_hdr)
        for i,v in enumerate(vals,start=1): assumptions.write(i,j,v)
        defined="Options"+re.sub(r"[^A-Za-z0-9]","",label)
        wb.define_name(defined,f"=Assumptions!${col}$2:${col}${len(vals)+1}")
        listcols[label]=f"={defined}"
    for labelcell,selectcell,label in zip(["A4","D4","G4","J4"],["C4","F4","I4","L4"],selects):
        ws.write(labelcell,label,f_filter); ws.write(selectcell,"All",f_filter)
        ws.data_validation(selectcell,{"validate":"list","source":listcols[label]})
    # KPI cards; numerator and denominator honor all four selector values.
    filt='(IF($C$4="All",1,ReconModel[region_id]=$C$4))*(IF($F$4="All",1,ReconModel[product_code]=$F$4))*(IF($I$4="All",1,ReconModel[source_system]=$I$4))*(IF($L$4="All",1,ReconModel[sourcing_channel]=$L$4))'
    book=f"SUMPRODUCT({filt}*ReconModel[outstanding_principal_num])"
    true_npa=f"SUMPRODUCT({filt}*ReconModel[true_npa_rupees])"
    finance=f"SUMPRODUCT({filt}*ReconModel[finance_npa_rupees])"
    risk=f"SUMPRODUCT({filt}*ReconModel[risk_npa_rupees])"
    stress=f"SUMPRODUCT({filt}*(ReconModel[asset_category]=\"SMA-2\")*ReconModel[outstanding_principal_num]*(IF(ReconModel[secured_flag]=\"Y\",Assumptions!$B$3,Assumptions!$B$4)-ReconModel[provision_rate]))*Assumptions!$B$2"
    # Add security and rate attributes to recon model for stressed formula.
    recon["secured_flag"]=recon.product_code.map(dict(zip(products.product_code,products.secured_flag))).fillna("N")
    rate_lookup={"Standard":0.004,"SMA-0":0.004,"SMA-1":0.004,"SMA-2":0.004,"NPA":0.15}
    recon["provision_rate"]=[(0.25 if a=="NPA" and s!="Y" else rate_lookup.get(a,0.004)) for a,s in zip(recon.asset_category,recon.secured_flag)]
    # Replace ReconModel sheet with the enriched version for formulas.
    wb.get_worksheet_by_name("ReconModel").hide()
    sheet("ReconDetail",recon,"ReconDetail")
    # Use filtered KPI expressions against recon detail.
    filt=filt.replace("ReconModel[","ReconDetail[")
    book=f"SUMPRODUCT({filt}*ReconDetail[outstanding_principal_num])"; true_npa=f"SUMPRODUCT({filt}*ReconDetail[true_npa_rupees])"; finance=f"SUMPRODUCT({filt}*ReconDetail[finance_npa_rupees])"; risk=f"SUMPRODUCT({filt}*ReconDetail[risk_npa_rupees])"
    stress=f"SUMPRODUCT({filt}*(ReconDetail[asset_category]=\"SMA-2\")*ReconDetail[outstanding_principal_num]*(IF(ReconDetail[secured_flag]=\"Y\",Assumptions!$B$3,Assumptions!$B$4)-ReconDetail[provision_rate]))*Assumptions!$B$2"
    stress_cached=float((recon.loc[recon.asset_category.eq("SMA-2"),"outstanding_principal_num"]*(np.where(recon.loc[recon.asset_category.eq("SMA-2"),"secured_flag"].eq("Y"),0.15,0.25)-recon.loc[recon.asset_category.eq("SMA-2"),"provision_rate"])).sum()*0.25)
    cards=[("A6:C6","A7:C8","Gross loan book",f"={book}",float(recon.outstanding_principal_num.sum())),("D6:F6","D7:F8","True gross NPA",f"={true_npa}",float(recon.true_npa_rupees.sum())),("G6:I6","G7:I8","Gross NPA ratio",f"=IFERROR({true_npa}/{book},0)",float(recon.true_npa_rupees.sum()/recon.outstanding_principal_num.sum())),("J6:L6","J7:L8","Finance → true variance",f"={true_npa}-{finance}",float(recon.true_npa_rupees.sum()-recon.finance_npa_rupees.sum())),("M6:N6","M7:N8","SMA-2 stress uplift",f"={stress}",stress_cached)]
    for lrg,valrg,label,formula,cached in cards:
        ws.merge_range(lrg,label,f_label); ws.merge_range(valrg,"",f_card_pct if "ratio" in label else f_card); ws.write_formula(valrg.split(":")[0],formula,f_card_pct if "ratio" in label else f_card,cached)
    # Panel tables generated from workbook formulas, then charts linked to them.
    ws.merge_range("A10:G10","1 · REQUIRED PROVISIONING AND SMA-2 STRESS",f_hdr)
    ws.merge_range("H10:N10","2 · NPA CONCENTRATION AND AUTHORITY",f_hdr)
    ws.merge_range("A25:G25","3 · THE BOOK IS MOVING; COLLECTIONS VARY BY BRANCH",f_hdr)
    ws.merge_range("H25:N25","4 · ONE NPA NUMBER, WITH BOTH REPORTS RECONCILED",f_hdr)
    # Formula-driven chart ranges live on a hidden sheet. Every dashboard panel responds to all selectors.
    model=wb.add_worksheet("DashboardModel"); model.hide()
    fprov='(IF(\'CRO Dashboard\'!$C$4="All",1,ProvisionModel[region_id]=\'CRO Dashboard\'!$C$4))*(IF(\'CRO Dashboard\'!$F$4="All",1,ProvisionModel[product_code]=\'CRO Dashboard\'!$F$4))*(IF(\'CRO Dashboard\'!$I$4="All",1,ProvisionModel[source_system]=\'CRO Dashboard\'!$I$4))*(IF(\'CRO Dashboard\'!$L$4="All",1,ProvisionModel[sourcing_channel]=\'CRO Dashboard\'!$L$4))'
    frecon='(IF(\'CRO Dashboard\'!$C$4="All",1,ReconDetail[region_id]=\'CRO Dashboard\'!$C$4))*(IF(\'CRO Dashboard\'!$F$4="All",1,ReconDetail[product_code]=\'CRO Dashboard\'!$F$4))*(IF(\'CRO Dashboard\'!$I$4="All",1,ReconDetail[source_system]=\'CRO Dashboard\'!$I$4))*(IF(\'CRO Dashboard\'!$L$4="All",1,ReconDetail[sourcing_channel]=\'CRO Dashboard\'!$L$4))'
    model.write_row(0,0,["Asset class","Current provision","Stressed provision"])
    categories=["Standard","SMA-0","SMA-1","SMA-2","NPA"]
    for i,cat in enumerate(categories,start=1):
        model.write(i,0,cat); f=f'SUMPRODUCT((ProvisionModel[asset_category]=A{i+1})*{fprov}*ProvisionModel[provision_rupees])'; current=float(prov.loc[prov.asset_category.eq(cat),"provision_rupees"].sum()); model.write_formula(i,1,f"={f}",None,current)
        sf=f'SUMPRODUCT((ProvisionModel[asset_category]=A{i+1})*{fprov}*ProvisionModel[outstanding_principal_num]*(IF(ProvisionModel[secured_flag]="Y",Assumptions!$B$3,Assumptions!$B$4)-ProvisionModel[provision_rate]))*Assumptions!$B$2'
        add=float(prov.loc[prov.asset_category.eq(cat)].apply(lambda r:r.outstanding_principal_num*((0.15 if r.secured_flag=="Y" else 0.25)-r.provision_rate),axis=1).sum()*0.25) if cat=="SMA-2" else 0.0
        model.write_formula(i,2,f"=B{i+1}+IF(A{i+1}=\"SMA-2\",{sf},0)",None,current+add)
    # Top branches / products are fixed label sets; the values recalculate under selectors.
    top_br=br.sort_values("npa_rupees",ascending=False).head(12); model.write_row(0,4,["Branch","NPA rupees"])
    branch_names=dict(zip(branches.ifsc,branches.branch_name))
    for i,r in enumerate(top_br.itertuples(index=False),start=1):
        label=branch_names.get(r.branch_ifsc,r.branch_ifsc); model.write(i,4,label)
        f=f'SUMPRODUCT((ReconDetail[branch_ifsc]="{r.branch_ifsc}")*{frecon}*ReconDetail[true_npa_rupees])'; model.write_formula(i,5,f"={f}",None,float(r.npa_rupees))
    model.write_row(0,17,["Product","NPA principal"])
    for i,code in enumerate(products.product_code.astype(str),start=1):
        model.write(i,17,code); f=f'SUMPRODUCT((ReconDetail[product_code]="{code}")*{frecon}*ReconDetail[true_npa_rupees])'; cached=float(recon.loc[recon.product_code.eq(code),"true_npa_rupees"].sum()); model.write_formula(i,18,f"={f}",None,cached)
    source_names=["CBS-M","CBS-P",""]; model.write_row(0,7,["Source","Sep 30 est","Oct 31"])
    movdet=df("loan_book_movement_detail")
    for i,source in enumerate(source_names,start=1):
        label=source if source else "Unmapped"; model.write(i,7,label)
        for j,col in [(8,"sep30_estimated_balance"),(9,"oct31_balance")]:
            f=f'SUMPRODUCT((MovementDetail[source_system]="{source}")*(IF(\'CRO Dashboard\'!$C$4="All",1,MovementDetail[region_id]=\'CRO Dashboard\'!$C$4))*(IF(\'CRO Dashboard\'!$F$4="All",1,MovementDetail[product_code]=\'CRO Dashboard\'!$F$4))*(IF(\'CRO Dashboard\'!$I$4="All",1,MovementDetail[source_system]=\'CRO Dashboard\'!$I$4))*(IF(\'CRO Dashboard\'!$L$4="All",1,MovementDetail[sourcing_channel]=\'CRO Dashboard\'!$L$4))*MovementDetail[{col}])'
            cached=float(movdet.loc[movdet.source_system.fillna("").eq(source),col].sum()); model.write_formula(i,j,f"={f}",None,cached)
    model.write_row(0,11,["Month","Collection efficiency"]); coll_detail=df("collection_efficiency_detail")
    for i,month in enumerate(["2026-05","2026-06","2026-07","2026-08","2026-09","2026-10"],start=1):
        model.write(i,11,month)
        # Use separate SUMPRODUCT numerator/denominator to keep the metric formula auditable.
        numf=f'SUMPRODUCT((CollectionDetail[month]=L{i+1})*(IF(\'CRO Dashboard\'!$C$4="All",1,CollectionDetail[region_id]=\'CRO Dashboard\'!$C$4))*(IF(\'CRO Dashboard\'!$F$4="All",1,CollectionDetail[product_code]=\'CRO Dashboard\'!$F$4))*(IF(\'CRO Dashboard\'!$I$4="All",1,CollectionDetail[source_system]=\'CRO Dashboard\'!$I$4))*(IF(\'CRO Dashboard\'!$L$4="All",1,CollectionDetail[sourcing_channel]=\'CRO Dashboard\'!$L$4))*CollectionDetail[collected_cash_rupees])'
        denf=numf.replace("collected_cash_rupees","due_rupees"); g=coll_detail[coll_detail.month.eq(month)]; cached=float(g.collected_cash_rupees.sum()/g.due_rupees.sum()) if g.due_rupees.sum() else 0
        model.write_formula(i,12,f"=IFERROR({numf}/{denf},0)",None,cached)
    model.write_row(0,14,["Report","NPA rupees"])
    for i,(label,col) in enumerate([("Finance","finance_npa_rupees"),("Reconstructed","true_npa_rupees"),("Risk","risk_npa_rupees")],start=1):
        model.write(i,14,label); f=f'SUMPRODUCT({frecon}*ReconDetail[{col}])'; model.write_formula(i,15,f"={f}",None,float(recon[col].sum()))
    class_colors={"Standard":"#639922","SMA-0":"#378ADD","SMA-1":"#EF9F27","SMA-2":"#BA7517","NPA":"#D85A30"}
    current_points=[{"fill":{"color":class_colors[c]}} for c in categories]
    stress_points=[{"fill":{"color":class_colors[c],"transparency":45},"border":{"color":class_colors[c]}} for c in categories]
    chart=wb.add_chart({"type":"column"}); chart.add_series({"name":"Current provision","categories":["DashboardModel",1,0,5,0],"values":["DashboardModel",1,1,5,1],"points":current_points}); chart.add_series({"name":"Stressed provision","categories":["DashboardModel",1,0,5,0],"values":["DashboardModel",1,2,5,2],"points":stress_points}); chart.set_title({"name":"Required provision and SMA-2 stress"}); chart.set_size({"width":450,"height":230}); chart.set_legend({"position":"bottom"}); ws.insert_chart("A11",chart)
    chart=wb.add_chart({"type":"bar"}); chart.add_series({"name":"True NPA principal","categories":["DashboardModel",1,4,12,4],"values":["DashboardModel",1,5,12,5],"fill":{"color":RED}}); chart.set_title({"name":"Priority branches"}); chart.set_size({"width":220,"height":230}); chart.set_legend({"none":True}); ws.insert_chart("H11",chart)
    chart=wb.add_chart({"type":"column"}); chart.add_series({"name":"True NPA principal","categories":["DashboardModel",1,17,len(products),17],"values":["DashboardModel",1,18,len(products),18],"fill":{"color":RED}}); chart.set_title({"name":"NPA by product"}); chart.set_size({"width":220,"height":230}); chart.set_legend({"none":True}); ws.insert_chart("K11",chart)
    chart=wb.add_chart({"type":"column"}); chart.add_series({"name":"Sep 30 estimated","categories":["DashboardModel",1,7,3,7],"values":["DashboardModel",1,8,3,8],"fill":{"color":BLUE}}); chart.add_series({"name":"Oct 31","categories":["DashboardModel",1,7,3,7],"values":["DashboardModel",1,9,3,9],"fill":{"color":TEAL}}); chart.set_title({"name":"Book movement; September estimated"}); chart.set_size({"width":220,"height":220}); ws.insert_chart("A27",chart)
    chart=wb.add_chart({"type":"line"}); chart.add_series({"name":"Collection efficiency","categories":["DashboardModel",1,11,6,11],"values":["DashboardModel",1,12,6,12],"line":{"color":GREEN,"width":2.25},"marker":{"type":"circle","size":5}}); chart.set_title({"name":"Monthly collection efficiency"}); chart.set_y_axis({"num_format":"0%"}); chart.set_size({"width":220,"height":220}); ws.insert_chart("E27",chart)
    chart=wb.add_chart({"type":"bar"}); chart.add_series({"name":"NPA rupees","categories":["DashboardModel",1,14,3,14],"values":["DashboardModel",1,15,3,15],"points":[{"fill":{"color":BLUE}},{"fill":{"color":RED}},{"fill":{"color":AMBER}}]}); chart.set_title({"name":"Finance → reconstructed → Risk"}); chart.set_size({"width":450,"height":220}); chart.set_legend({"none":True}); ws.insert_chart("H27",chart)
    ws.set_column("A:N",12); ws.set_column("A:A",15); ws.set_column("H:H",15); ws.set_row(9,22); ws.set_row(24,22); ws.print_area("A1:N44")
    ws.merge_range("A43:N44","All four panels and KPI cards recalculate for the four selector values above. Support tables contain the row-level detail. September book movement is an estimate because the source pack has no September balance snapshot.",wb.add_format({"text_wrap":True,"font_color":MUTED,"italic":True}))
    methods=wb.add_worksheet("Methods"); methods.write_row(0,0,["Method","Definition / limitation"],f_hdr)
    method_rows=[("DPD","Oldest unpaid EMI amount; payment clears oldest dues first; due-date day counts as day 1."),("Payment eligibility","SUCCESS payments count only while unreversed as of the measurement date; BOUNCED attempts are excluded."),("Borrower NPA","Any NPA on a resolved borrower makes all loans for that borrower NPA."),("True NPA ratio","NPA outstanding principal / all outstanding principal; October CBS extract used as balance benchmark when account extract conflicts."),("Provision","Supplied matrix rates: Standard and SMA 0.4%; NPA 15% secured / 25% unsecured, treated as substandard NPA."),("Stress","Editable share of current SMA-2 balance moved to NPA rates; stress uplift is incremental provision only."),("September DPD","Calculated using payments and due schedule through 2026-09-30."),("September book estimate","No September snapshot exists. Estimated as October CBS balance plus estimated October principal collections (eligible October cash times the scheduled principal share); October originations start from zero. Proxy, not source-reported history."),("Identity resolution","Vendor legacy mapping first; exact valid PAN duplicates second. No fuzzy name/DOB/phone matching."),("Data quality","Conflicts remain auditable in outputs/data_quality_log.csv; no raw rows are deleted.")]
    for i,r in enumerate(method_rows,start=1): methods.write_row(i,0,r)
    methods.set_column("A:A",28); methods.set_column("B:B",112); methods.freeze_panes(1,0)
    wb.close(); return path

def make_pdf(path,title,subtitle,body,onepage=False):
    doc=SimpleDocTemplate(str(path),pagesize=landscape(A4) if onepage else A4,rightMargin=16*mm,leftMargin=16*mm,topMargin=13*mm,bottomMargin=13*mm)
    styles=getSampleStyleSheet(); styles.add(ParagraphStyle(name="MainTitle",parent=styles["Title"],textColor=colors.HexColor(NAVY),fontSize=20,leading=24,spaceAfter=4)); styles.add(ParagraphStyle(name="Section",parent=styles["Heading2"],textColor=colors.HexColor(TEAL),fontSize=11,leading=14,spaceBefore=7,spaceAfter=3)); styles.add(ParagraphStyle(name="Small",parent=styles["BodyText"],fontSize=8,leading=10)); styles.add(ParagraphStyle(name="Tiny",parent=styles["BodyText"],fontSize=7,leading=8))
    story=[Paragraph(title,styles["MainTitle"]),Paragraph(subtitle,styles["Small"]),Spacer(1,5)]
    for item in body:
        if isinstance(item,tuple) and item[0]=="h": story.append(Paragraph(item[1],styles["Section"]))
        elif isinstance(item,tuple) and item[0]=="table":
            t=Table(item[1],colWidths=item[2] if len(item)>2 else None,repeatRows=1)
            t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor(NAVY)),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7),("LEADING",(0,0),(-1,-1),8),("GRID",(0,0),(-1,-1),0.25,colors.HexColor("#BCCCDC")),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F0F4F8")]),("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4),("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),3)])); story.append(t); story.append(Spacer(1,4))
        else: story.append(Paragraph(str(item),styles["Small"]))
    doc.build(story)

def create_dashboard_preview(path):
    """Render the exact Stage 3 headline measures and four panels as a one-page visual."""
    im=Image.new("RGB",(1800,1125),"#F3F6F9"); d=ImageDraw.Draw(im)
    regular=ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf",20); small=ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf",15); bold=ImageFont.truetype("C:/Windows/Fonts/seguisb.ttf",28); titlefont=ImageFont.truetype("C:/Windows/Fonts/seguisb.ttf",36)
    recon=df("finance_risk_true_reconciliation"); metrics=df("npa_summary").set_index("measure"); provision=df("branch_provisioning"); branch=df("branch_npa").sort_values("npa_rupees",ascending=False).head(8); movement=df("loan_book_movement"); collection=df("collection_efficiency_detail")
    d.rectangle((0,0,1800,112),fill=NAVY); d.text((38,18),"OCTOBER LOAN BOOK: RECONCILE BEFORE ACTION",font=titlefont,fill="white"); d.text((40,68),"CRO dashboard | Hubballi Zone | 31 October 2026",font=small,fill="#D8E6EF")
    card_data=[("GROSS BOOK",float(metrics.loc["True reconstructed"].total_book_rupees),"money"),("TRUE NPA",float(metrics.loc["True reconstructed"].npa_rupees),"money"),("TRUE NPA RATIO",float(metrics.loc["True reconstructed"].npa_ratio),"pct"),("FINANCE NPA",float(metrics.loc["Finance reported"].npa_rupees),"money"),("RISK NPA",float(metrics.loc["Risk reported"].npa_rupees),"money")]
    x=38
    for label,value,kind in card_data:
        d.rounded_rectangle((x,128,x+330,226),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((x+18,141),label,font=small,fill=MUTED); txt=pct(value) if kind=="pct" else f"INR {value/1e7:,.1f} cr"; d.text((x+18,171),txt,font=bold,fill=RED if "NPA" in label else NAVY); x+=345
    panels=[(38,252,866,649,"1  PROVISION AND SMA-2 STRESS"),(914,252,1762,649,"2  RISK CONCENTRATION AND APPROVAL"),(38,675,866,1070,"3  BOOK MOVEMENT AND COLLECTIONS"),(914,675,1762,1070,"4  FINANCE, RECONSTRUCTED, RISK")]
    for x1,y1,x2,y2,label in panels:
        d.rounded_rectangle((x1,y1,x2,y2),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((x1+18,y1+13),label,font=bold,fill=NAVY)
    # Panel 1: current provisioning by asset category.
    provdet=df("provisioning_detail"); cats=["Standard","SMA-0","SMA-1","SMA-2","NPA"]; values=[float(provdet.loc[provdet.asset_category.eq(c),"provision_rupees"].sum()) for c in cats]; maxv=max(values+[1]);
    for i,(cat,val) in enumerate(zip(cats,values)):
        y=315+i*57; d.text((58,y),cat,font=regular,fill=NAVY); color={"Standard":"#639922","SMA-0":"#378ADD","SMA-1":"#EF9F27","SMA-2":"#BA7517","NPA":"#D85A30"}[cat]; d.rounded_rectangle((180,y+3,180+int(560*val/maxv),y+30),radius=8,fill=color); d.text((755,y+3),f"{val/1e7:.1f} cr",font=small,fill=MUTED)
    d.text((58,604),"SMA-2 stress share is editable in workbook Assumptions.",font=small,fill=MUTED)
    # Panel 2: highest branch NPA exposure and delegation flag count.
    maxb=max(branch.npa_rupees.max(),1)
    for i,r in enumerate(branch.itertuples(index=False)):
        y=315+i*37; d.text((934,y),str(r.branch_ifsc),font=small,fill=NAVY); d.rounded_rectangle((1060,y+2,1060+int(500*r.npa_rupees/maxb),y+22),radius=6,fill=RED); d.text((1575,y),f"{r.npa_rupees/1e7:.1f} cr",font=small,fill=MUTED)
    breach_count=len(df("delegation_breaches")); d.text((934,617),f"Delegation-limit breaches flagged: {breach_count:,} loans",font=small,fill=MUTED)
    # Panel 3: September opening proxy and monthly collections.
    mtotal=movement[["sep30_estimated_balance","oct31_balance"]].sum(); top=max(float(mtotal.max()),1)
    d.text((58,735),"Portfolio balance (Sep 30 estimate → Oct 31 CBS)",font=regular,fill=NAVY)
    for i,(label,val,color) in enumerate([("Sep 30 est",float(mtotal.sep30_estimated_balance),BLUE),("Oct 31 CBS",float(mtotal.oct31_balance),TEAL)]):
        y=777+i*45; d.text((58,y),label,font=small,fill=MUTED); d.rounded_rectangle((170,y,170+int(420*val/top),y+24),radius=6,fill=color); d.text((610,y),f"{val/1e7:.1f} cr",font=small,fill=NAVY)
    cm=collection.groupby("month").agg(collected=("collected_cash_rupees","sum"),due=("due_rupees","sum")); months=list(cm.index); eff=[float(cm.loc[m].collected/cm.loc[m].due) if cm.loc[m].due else 0 for m in months]
    d.text((58,878),"Collection efficiency (May–Oct)",font=regular,fill=NAVY); pts=[]
    for i,v in enumerate(eff):
        px=100+i*115; py=1014-int(95*v); pts.append((px,py)); d.text((px-32,1022),months[i][-2:],font=small,fill=MUTED)
    if len(pts)>1: d.line(pts,fill=GREEN,width=5)
    for px,py in pts: d.ellipse((px-7,py-7,px+7,py+7),fill=GREEN)
    # Panel 4: three NPA reports on the identical CBS month-end denominator.
    measures=[("Finance",float(metrics.loc["Finance reported"].npa_rupees),BLUE),("Reconstructed",float(metrics.loc["True reconstructed"].npa_rupees),RED),("Risk",float(metrics.loc["Risk reported"].npa_rupees),AMBER)]; maxn=max(v for _,v,_ in measures)
    for i,(name,val,color) in enumerate(measures):
        y=760+i*80; d.text((934,y),name,font=regular,fill=NAVY); d.rounded_rectangle((1090,y+2,1090+int(500*val/maxn),y+32),radius=8,fill=color); d.text((1610,y+2),f"{val/1e7:.1f} cr",font=small,fill=MUTED)
    d.text((934,1017),"Same CBS control total used as the denominator.",font=small,fill=MUTED)
    im.save(path)

def create_recommendation_preview(path,allocation,holds,metrics,branches):
    im=Image.new("RGB",(1800,1125),"#F3F6F9"); d=ImageDraw.Draw(im)
    reg=ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf",17); small=ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf",14); bold=ImageFont.truetype("C:/Windows/Fonts/seguisb.ttf",28); title=ImageFont.truetype("C:/Windows/Fonts/seguisb.ttf",34)
    d.rectangle((0,0,1800,105),fill=NAVY); d.text((35,16),"RISK COMMITTEE | DECISION AND CONTROL PLAN",font=title,fill="white"); d.text((38,65),"Project Ekatra · Hubballi Zone · October 2026 evidence",font=small,fill="#D8E6EF")
    # Three NPA views on a shared CBS balance denominator.
    xpos=[35,625,1215]; labels=["FINANCE", "RECONSTRUCTED", "RISK"]; keys=["Finance reported","True reconstructed","Risk reported"]
    for x,label,key in zip(xpos,labels,keys):
        rr=metrics.loc[key]; d.rounded_rectangle((x,122,x+550,220),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((x+18,135),label,font=small,fill=MUTED); d.text((x+18,164),f"INR {float(rr.npa_rupees)/1e7:,.1f} cr  |  {pct(float(rr.npa_ratio))}",font=bold,fill=RED if label=="RECONSTRUCTED" else NAVY)
    d.rounded_rectangle((35,240,870,704),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((55,258),"25 RECOVERY OFFICERS | ALLOCATION BY NPA",font=bold,fill=NAVY)
    assigned=allocation[allocation.officers.gt(0)].copy(); assigned=assigned.sort_values("officers",ascending=False)
    lines=[]
    for r in assigned.itertuples(index=False): lines.append(f"{r.branch_ifsc}:{int(r.officers)}")
    for i in range(0,len(lines),4): d.text((58,310+(i//4)*42),"   ·   ".join(lines[i:i+4]),font=reg,fill=NAVY)
    d.text((58,652),"Largest-remainder split by reconstructed NPA principal; full branch list in recovery_officer_allocation.csv.",font=small,fill=MUTED)
    d.rounded_rectangle((900,240,1765,704),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((922,258),"TEMPORARY LENDING CONTROL",font=bold,fill=NAVY)
    d.text((922,307),"Dual approval where any loan exceeded its supplied grade/product limit.",font=reg,fill=NAVY)
    for i in range(0,len(holds),5): d.text((922,350+(i//5)*34),", ".join(holds[i:i+5]) or "No branch holds",font=small,fill=RED)
    d.text((922,665),"Lift after file review and a clean authority sample.",font=small,fill=MUTED)
    d.rounded_rectangle((35,726,870,1058),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((55,744),"CLOSE BEFORE APRIL 2027",font=bold,fill=NAVY)
    for i,t in enumerate(["Resolve 100 extra loan rows and 2 absent loan IDs.","Reconcile the ₹2.33bn loan-account/CBS balance gap.","Repair customer PAN/mobile gaps and approve identity links.","Make EMI, payment and month-end balance lineage traceable."]): d.text((60,798+i*48),"•  "+t,font=reg,fill=NAVY)
    d.rounded_rectangle((900,726,1765,1058),radius=12,fill="white",outline="#D2DCE5",width=2); d.text((922,744),"COST, OWNER AND REVIEW TEST",font=bold,fill=NAVY)
    blocks=["Staffing uses the 25 existing recovery officers. No salary or travel cost was supplied; incremental cost cannot be quantified.","Owners: Recovery Operations (30-day review), Credit Risk (dual approval), Data Platform and Operations (source/identity closure).","Change the deployment if 30-day collection and recovery evidence changes branch priority. Restore authority only after a clean sample."]
    for i,t in enumerate(blocks):
        y=795+i*77
        for j,line in enumerate(textwrap.wrap(t,88)): d.text((924,y+j*21),line,font=small,fill=NAVY)
    d.text((38,1081),"Source basis: CBS October snapshot reconciles to the manifest; loan_accounts.csv does not. True NPA is an operational reconstruction, not a regulatory sign-off.",font=small,fill=MUTED)
    im.save(path)

def generate():
    SUB.mkdir(exist_ok=True); (SUB/"outputs").mkdir(exist_ok=True); (SUB/"sql").mkdir(exist_ok=True); (SUB/"src").mkdir(exist_ok=True); (SUB/"docs").mkdir(exist_ok=True)
    summary=json.loads((OUT/"run_summary.json").read_text(encoding="utf-8")); metrics=df("npa_summary").set_index("measure"); true=metrics.loc["True reconstructed"]; finance=metrics.loc["Finance reported"]; risk=metrics.loc["Risk reported"]
    workbook=create_workbook()
    shotdir=SUB/"docs"/"screenshots"; shotdir.mkdir(parents=True,exist_ok=True)
    preview=shotdir/"cro_dashboard_preview.png"; create_dashboard_preview(preview)
    branch=df("branch_npa").sort_values("npa_rupees",ascending=False).head(7)
    allocation=df("recovery_officer_allocation"); allocation_text="; ".join(f"{r.branch_ifsc}: {r.officers}" for r in allocation.itertuples(index=False))
    holds=df("branch_approval_recommendation"); hold_ids=holds.loc[holds.breach_loans>0,"branch_ifsc"].tolist(); hold_text=", ".join(hold_ids) if hold_ids else "No branch-level sanction exceeded the supplied authority matrix."
    body=[("h","Decision request"),"Use the reconstructed DPD and borrower identity view as the interim operational signal; reconcile the source balance conflict before any regulatory filing. Apply the controls below while the source discrepancy is closed.",("h","What the delivered source files show"),("table",[["Measure","NPA rupees","Loan book","Gross NPA"]]+[[m,money(float(r.npa_rupees)),money(float(r.total_book_rupees)),pct(float(r.npa_ratio))] for m,r in metrics.iterrows()],[90*mm,45*mm,45*mm,35*mm]),("h","Action priorities"),("table",[["Branch IFSC","NPA ₹","NPA ratio"]]+[[r.branch_ifsc,money(r.npa_rupees),pct(r.npa_ratio)] for r in branch.itertuples(index=False)],[55*mm,45*mm,35*mm]),("h","Decisions, cost and owners"),f"Recovery staffing: assign all 25 existing recovery officers proportional to reconstructed NPA principal using largest-remainder allocation. Initial branch counts: {allocation_text}. Review after 30 days against collection efficiency and recovery outcomes. The pack supplies no salary, travel or field-capacity cost; no cost is invented.\nLending authority: dual approval at branches with verified above-limit sanctions: {hold_text}. Test = any sanction exceeding the supplied grade/product limit; scope is temporary pending file review, with affected loan counts in branch_approval_recommendation.csv. Owner: branch manager and Credit Risk.\nApril 2027 readiness: Data Platform closes the 100 extra loan rows, two absent account IDs and ₹2.33bn account-to-CBS control gap; Operations resolves missing PAN/mobile and approves borrower links; Credit Risk reconciles DPD and balances monthly.",("h","Evidence that would change the decision"),"After source records and borrower links are reconciled, rerun the result. Reassign staff if 30-day collection and recovery evidence changes branch priority; restore approval powers after a clean sample shows no authority breach. Regulatory reliance requires the loan-account principal to reconcile to the CBS snapshot and all NPA loans to have traceable schedules, payments and customer identity.","Full allocation and branch control evidence: outputs/recovery_officer_allocation.csv and outputs/branch_approval_recommendation.csv. Source data are simulated; the disclosed discrepancies are delivery exceptions, not silent corrections."]
    rec_preview=shotdir/"risk_committee_recommendation_preview.png"; create_recommendation_preview(rec_preview,allocation,hold_ids,metrics,branch)
    rec_pdf=SUB/"Recommendation_to_Risk_Committee.pdf"; cv=pdfcanvas.Canvas(str(rec_pdf),pagesize=landscape(A4)); pw,ph=landscape(A4); cv.drawImage(str(rec_preview),0,0,width=pw,height=ph,preserveAspectRatio=False); cv.setFillColor(colors.HexColor(NAVY)); cv.setFont("Helvetica",5); cv.drawString(8,4,"Board Risk Committee recommendation · 25 recovery officer allocation and lending controls"); cv.showPage(); cv.save()
    dashboard_pdf=SUB/"CRO_Dashboard_One_Page.pdf"; cv=pdfcanvas.Canvas(str(dashboard_pdf),pagesize=landscape(A4)); pw,ph=landscape(A4); cv.drawImage(str(preview),0,0,width=pw,height=ph,preserveAspectRatio=False); cv.setFillColor(colors.HexColor(NAVY)); cv.setFont("Helvetica",5); cv.drawString(8,4,"Project Ekatra CRO dashboard · 31 October 2026 · Filterable Excel model in Project_Ekatra_CRO_Dashboard.xlsx"); cv.showPage(); cv.save()
    # Stage 1/2 evidence report with source controls, warehouse differences and DPD/NPA bridge.
    dq=df("data_quality_log"); manifest=df("file_reconciliation"); warehouse=df("warehouse_comparison"); balances=df("balance_source_reconciliation"); dpd=df("loan_dpd_sep_oct"); dpd_summary=dpd.groupby(["as_of","asset_category"]).size().reset_index(name="loan_count")
    dq_summary=dq.groupby(["rule","severity"],dropna=False).agg(rows_affected=("record_key","size"),rupee_impact=("rupees","sum")).reset_index().sort_values("rows_affected",ascending=False).head(22)
    qbody=[("h","Executive summary"),f"The supplied CBS snapshot reconciles to its manifest control at ₹{float(balances.loc[balances.source.eq('cbs_extract_oct2026'),'reported_balance_rupees'].iloc[0]):,.2f}. The loan-account extract does not: {int(manifest.loc[manifest.file_name.eq('loan_accounts.csv'),'actual_rows'].iloc[0]):,} rows arrived versus {int(manifest.loc[manifest.file_name.eq('loan_accounts.csv'),'expected_rows'].iloc[0]):,} expected, and its recorded principal differs materially from the control. The October CBS balance is used as the consistent denominator for Finance, Risk and reconstructed NPA ratios.",("h","Manifest and balance controls"),("table",[["Source","Rows","Distinct loans","Reported balance","Delta vs CBS"]]+[[r.source,f"{r.source_rows:,}",f"{r.distinct_loan_ids:,}",f"₹{r.reported_balance_rupees:,.2f}",f"₹{r.difference_vs_cbs_rupees:,.2f}"] for r in balances.itertuples(index=False)],[42*mm,20*mm,25*mm,45*mm,45*mm]),("h","Warehouse result"),f"Loan-level CBS-to-DWH comparison flags {len(warehouse):,} row/field differences. See outputs/warehouse_comparison.csv for the exact loan, field and balance delta. The DWH manifest has {int(manifest.loc[manifest.file_name.eq('dw_snapshot_oct2026.csv'),'actual_rows'].iloc[0]):,} rows against {int(manifest.loc[manifest.file_name.eq('dw_snapshot_oct2026.csv'),'expected_rows'].iloc[0]):,} expected.",("h","Largest data-quality findings"),("table",[["Rule","Severity","Rows","Rupees affected"]]+[[r.rule,r.severity,f"{r.rows_affected:,}",f"₹{r.rupee_impact:,.2f}" if pd.notna(r.rupee_impact) else "—"] for r in dq_summary.itertuples(index=False)],[58*mm,24*mm,24*mm,50*mm]),("h","DPD output coverage"),("table",[["As of","Category","Loans"]]+[[r.as_of,r.asset_category,f"{r.loan_count:,}"] for r in dpd_summary.itertuples(index=False)],[45*mm,55*mm,25*mm]),("h","NPA reconciliation"),("table",[["Measure","NPA amount","Common CBS denominator","Gross NPA"]]+[[m,f"₹{r.npa_rupees:,.2f}",f"₹{r.total_book_rupees:,.2f}",pct(r.npa_ratio)] for m,r in metrics.iterrows()],[48*mm,45*mm,50*mm,28*mm]),"Interpretation: FIFO successful cash allocation and borrower-level NPA contagion are detailed in the source output. The reconstructed figure sits between Finance and Risk; the line-by-line class and amount bridge is provided in CSV. Source inconsistencies are retained as exceptions, not silently corrected."]
    make_pdf(SUB/"Data_Quality_and_Reconciliation_Report.pdf","SOURCE COMPLETENESS AND NPA RECONCILIATION","Project Ekatra · Stage 1 and Stage 2 evidence · October 2026",qbody,onepage=False)
    # 15-minute presentation deck.
    prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
    def slide(title, bullets, note=None):
        s=prs.slides.add_slide(prs.slide_layouts[6]); bg=s.background.fill; bg.solid(); bg.fore_color.rgb=RGBColor(18,48,71)
        box=s.shapes.add_textbox(Inches(.6), Inches(.35), Inches(12), Inches(.65)); p=box.text_frame.paragraphs[0]; p.text=title; p.font.size=Pt(27); p.font.bold=True; p.font.color.rgb=RGBColor(255,255,255)
        for i,b in enumerate(bullets):
            tb=s.shapes.add_textbox(Inches(.9), Inches(1.35+i*.82), Inches(11.7), Inches(.65)); pp=tb.text_frame.paragraphs[0]; pp.text=b; pp.font.size=Pt(20); pp.font.color.rgb=RGBColor(225,238,245)
        if note:
            tb=s.shapes.add_textbox(Inches(.9), Inches(6.55), Inches(11.7), Inches(.55)); pp=tb.text_frame.paragraphs[0]; pp.text=note; pp.font.size=Pt(10); pp.font.color.rgb=RGBColor(155,191,205)
    slide("PROJECT EKATRA | ONE LOAN BOOK, TWO ANSWERS",["Board Risk Committee · Hubballi Zone · 14 December 2026","Decision: establish one defensible loan-level risk view before acting on branch outcomes"],"Presenter script and demo sequence are in docs/15_minute_presentation_script.md")
    slide("THE DATA DOES NOT SUPPORT A CLEAN HANDOVER",["17 manifest-listed files reconcile; loan_accounts.csv does not","8,366 rows received vs 8,266 expected; 100 duplicate versions","₹7.420bn in loan_accounts vs ₹9.745bn control; use CBS snapshot as balance benchmark"],"These are source delivery inconsistencies. The raw files are preserved; exceptions identify each row and amount.")
    slide("DPD IS A FIFO CASH-APPLICATION QUESTION",["Successful payments only; bounced attempts excluded","Reversed successes are removed by reversal reference","Oldest overdue EMI clears first; partial payment does not reset DPD","Borrower NPA contagion follows explicit identity crosswalk"],"The due date counts as day one, as the case context states.")
    slide("ONE NUMBER NEEDS A RECONCILED DENOMINATOR",[f"Finance: {money(float(finance.npa_rupees))} · {pct(float(finance.npa_ratio))}",f"Reconstructed: {money(float(true.npa_rupees))} · {pct(float(true.npa_ratio))}",f"Risk: {money(float(risk.npa_rupees))} · {pct(float(risk.npa_ratio))}","Bridge is loan-by-loan; do not compare department percentages without using the same balance base"],"Explain report-classification and balance deltas from finance_risk_true_reconciliation.csv.")
    slide("FOUR PANELS TURN RISK INTO ACTION",["1 Provision due and editable SMA-2 stress","2 Branch/product concentrations and exact delegated limits","3 Sep–Oct movement with stated proxy; six months of collections","4 Finance → reconstructed → Risk rupee bridge"],"Interactive Excel filters: region, product, source bank, sourcing channel.")
    slide("RECOMMEND A CONTROLLED RESPONSE",["Prioritize recovery outreach by verified overdue principal and collection efficiency","Second-line approval for every verified delegation breach","Close identity, loan snapshot, balance, and EMI/payment lineage gaps ahead of April 2027","Re-run before irreversible branch actions when source balance is reconciled"],"Costs are not quantified where no officer cost/capacity data was supplied.")
    slide("LIVE DEMO | TRACE A LOAN TO THE BOARD VIEW",["Run pipeline → inspect manifest reconciliation and DQ log","Open loan DPD Sep/Oct → trace one oldest unpaid due and payment status","Open loan-level finance/risk bridge → show rupee effects","Change SMA-2 stress input and filters in Excel dashboard"],"15 minutes total: 1 intro · 3 source completeness · 4 DPD/reconciliation · 4 dashboard · 3 decisions/Q&A")
    prs.save(SUB/"Project_Ekatra_Board_Presentation.pptx")
    # Add a visual dashboard slide so the deck presents the same evidence as the workbook/PDF.
    prs=Presentation(SUB/"Project_Ekatra_Board_Presentation.pptx")
    s=prs.slides.add_slide(prs.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor(243,246,249)
    tb=s.shapes.add_textbox(Inches(.4),Inches(.15),Inches(12.4),Inches(.55)); pp=tb.text_frame.paragraphs[0]; pp.text="THE SAME FOUR PANELS DRIVE THE CRO DECISION"; pp.font.size=Pt(24); pp.font.bold=True; pp.font.color.rgb=RGBColor(18,48,71)
    s.shapes.add_picture(str(preview),Inches(1.31),Inches(.70),width=Inches(10.7),height=Inches(6.69))
    prs.save(SUB/"Project_Ekatra_Board_Presentation.pptx")
    # Copy code, SQL, and generated result files into clean submission package.
    for p in (ROOT/"sql").glob("*.sql"): shutil.copy2(p,SUB/"sql"/p.name)
    for p in (ROOT/"src").glob("*.py"): shutil.copy2(p,SUB/"src"/p.name)
    for p in OUT.glob("*"): 
        if p.is_file(): shutil.copy2(p,SUB/"outputs"/p.name)
    shutil.copy2(ROOT/"README.md",SUB/"README.md")
    # Human-readable expected output values are generated from the actual run.
    npa=df("npa_summary").set_index("measure"); files=df("file_reconciliation"); bc=df("balance_source_reconciliation")
    expected=["# Expected outputs for this source pack","",f"- October CBS book: ₹{float(npa.loc['True reconstructed'].total_book_rupees):,.2f} (CBS control)",f"- Reconstructed NPA: ₹{float(npa.loc['True reconstructed'].npa_rupees):,.2f} / {pct(float(npa.loc['True reconstructed'].npa_ratio))}",f"- Finance NPA: ₹{float(npa.loc['Finance reported'].npa_rupees):,.2f} / {pct(float(npa.loc['Finance reported'].npa_ratio))}",f"- Risk NPA: ₹{float(npa.loc['Risk reported'].npa_rupees):,.2f} / {pct(float(npa.loc['Risk reported'].npa_ratio))}",f"- Manifest exceptions: {', '.join(files.loc[files.status.ne('PASS'),'file_name'].astype(str))}",f"- Warehouse comparison rows flagged: {len(df('warehouse_comparison')):,}",f"- Loan-level DPD rows: {len(df('loan_dpd_sep_oct')):,} (two dates)","","Values are refreshed from source on each run; consult outputs/run_summary.json and the CSV detail tables."]
    (SUB/"docs"/"expected_outputs.md").write_text("\n".join(expected),encoding="utf-8")
    # Produce a second compact screenshot focused on the report bridge.
    screen=Image.new("RGB",(1400,720),"#F3F6F9"); draw=ImageDraw.Draw(screen); f=ImageFont.truetype("C:/Windows/Fonts/seguisb.ttf",30); fr=ImageFont.truetype("C:/Windows/Fonts/segoeui.ttf",23)
    draw.rectangle((0,0,1400,90),fill=NAVY); draw.text((35,22),"NPA RECONCILIATION | COMMON CBS BASE",font=f,fill="white")
    for i,label in enumerate(["Finance reported","True reconstructed","Risk reported"]):
        rr=npa.loc[label]; y=170+i*145; draw.text((50,y),label,font=fr,fill=NAVY); ratio=float(rr.npa_ratio); draw.rounded_rectangle((350,y+3,350+int(750*ratio/max(float(npa.npa_ratio.max()),.001)),y+45),radius=10,fill=[BLUE,RED,AMBER][i]); draw.text((1130,y+6),f"{money(float(rr.npa_rupees))} | {pct(ratio)}",font=fr,fill=NAVY)
    screen.save(SUB/"docs"/"screenshots"/"npa_reconciliation_preview.png")
    return workbook

if __name__=="__main__": print(generate())
