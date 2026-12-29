"""Create the six named hand-in files requested for the Ekatra submission."""
from pathlib import Path
import shutil
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, KeepTogether

ROOT = Path(__file__).resolve().parents[1]
SUB = ROOT / "submission"
OUT = ROOT / "outputs"


def make_solution_pdf():
    source = ROOT / "docs" / "implementation_dossier.md"
    target = SUB / "Solution_Document.pdf"
    regular = Path("C:/Windows/Fonts/arial.ttf")
    bold = Path("C:/Windows/Fonts/arialbd.ttf")
    if regular.exists() and bold.exists():
        pdfmetrics.registerFont(TTFont("Ekatra", str(regular)))
        pdfmetrics.registerFont(TTFont("Ekatra-Bold", str(bold)))
        face, face_bold = "Ekatra", "Ekatra-Bold"
    else:
        face, face_bold = "Helvetica", "Helvetica-Bold"

    base = getSampleStyleSheet()
    base.add(ParagraphStyle(name="TitleE", parent=base["Title"], fontName=face_bold, fontSize=23,
                            leading=28, textColor=colors.HexColor("#123047"), alignment=TA_CENTER, spaceAfter=10))
    base.add(ParagraphStyle(name="H1E", parent=base["Heading1"], fontName=face_bold, fontSize=15,
                            leading=19, textColor=colors.HexColor("#123047"), spaceBefore=13, spaceAfter=7))
    base.add(ParagraphStyle(name="H2E", parent=base["Heading2"], fontName=face_bold, fontSize=11,
                            leading=14, textColor=colors.HexColor("#087E8B"), spaceBefore=9, spaceAfter=5))
    base.add(ParagraphStyle(name="BodyE", parent=base["BodyText"], fontName=face, fontSize=8.5,
                            leading=12, spaceAfter=5))
    base.add(ParagraphStyle(name="SmallE", parent=base["BodyText"], fontName=face, fontSize=7.2,
                            leading=9.5, leftIndent=8, spaceAfter=3, textColor=colors.HexColor("#334E68")))

    def inline(text):
        text = escape(text.strip())
        import re
        text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
        text = re.sub(r"`([^`]+)`", r"<font name='Courier'>\1</font>", text)
        return text

    story = []
    lines = source.read_text(encoding="utf-8").splitlines()
    in_code = False
    code = []
    first_title = True
    for line in lines:
        if line.startswith("```"):
            if in_code:
                story.append(Paragraph(inline("\n".join(code)), base["SmallE"]))
                story.append(Spacer(1, 3))
                code = []
            in_code = not in_code
            continue
        if in_code:
            code.append(line)
            continue
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("|---") or stripped.startswith("| -"):
            continue
        if stripped.startswith("|"):
            # Render Markdown table rows as compact readable text lines.
            cells = [c.strip() for c in stripped.strip("|").split("|")]
            if cells and all(set(c) <= {"-", ":"} for c in cells):
                continue
            story.append(Paragraph("  ·  ".join(inline(c) for c in cells if c), base["SmallE"]))
        elif stripped.startswith("# "):
            if first_title:
                story.append(Paragraph(inline(stripped[2:]), base["TitleE"]))
                first_title = False
            else:
                story.append(Paragraph(inline(stripped[2:]), base["H1E"]))
        elif stripped.startswith("## "):
            story.append(Paragraph(inline(stripped[3:]), base["H1E"]))
        elif stripped.startswith("### "):
            story.append(Paragraph(inline(stripped[4:]), base["H2E"]))
        elif stripped.startswith("- "):
            story.append(Paragraph("•  " + inline(stripped[2:]), base["BodyE"]))
        else:
            story.append(Paragraph(inline(stripped), base["BodyE"]))

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#D9E2EC"))
        canvas.line(18 * mm, 14 * mm, 192 * mm, 14 * mm)
        canvas.setFont(face, 7)
        canvas.setFillColor(colors.HexColor("#627D98"))
        canvas.drawString(18 * mm, 9 * mm, "Project Ekatra · Implementation dossier · Internal case-study submission")
        canvas.drawRightString(192 * mm, 9 * mm, str(doc.page))
        canvas.restoreState()

    doc = SimpleDocTemplate(str(target), pagesize=A4, rightMargin=18 * mm, leftMargin=18 * mm,
                            topMargin=17 * mm, bottomMargin=20 * mm, title="Project Ekatra Solution Document",
                            author="Meridian Crest Bank")
    doc.build(story, onFirstPage=footer, onLaterPages=footer)


def main():
    SUB.mkdir(exist_ok=True)
    results = SUB / "Results"
    results.mkdir(exist_ok=True)
    # Stage 2 exports; quality/summary audit files are separately named at submission root.
    stage2 = [
        "loan_dpd_sep_oct.csv", "dpd_classification_bridge.csv", "dpd_risk_reconciliation.csv",
        "finance_risk_true_reconciliation.csv", "finance_reconciliation_bridge.csv",
        "risk_reconciliation_bridge.csv", "npa_summary.csv", "branch_npa.csv", "product_npa.csv",
        "source_bank_npa.csv", "sourcing_channel_npa.csv", "branch_collection_efficiency.csv",
        "collection_efficiency_detail.csv", "loan_book_movement.csv", "loan_book_movement_detail.csv",
        "sourcing_claim_test.csv", "loan_age_performance.csv", "high_risk_watchlist.csv",
        "delegation_breaches.csv", "provisioning_detail.csv", "branch_provisioning.csv",
        "recovery_officer_allocation.csv", "branch_approval_recommendation.csv",
        "branch_target_performance.csv", "warehouse_comparison.csv", "balance_source_reconciliation.csv",
    ]
    for name in stage2:
        src = OUT / name
        if not src.exists():
            raise FileNotFoundError(f"Required result is missing: {src}")
        shutil.copy2(src, results / name)
    shutil.copy2(OUT / "data_quality_log.csv", SUB / "Data_Quality_Log.csv")
    shutil.copy2(SUB / "Project_Ekatra_CRO_Dashboard.xlsx", SUB / "Stage3_Workbook.xlsx")
    shutil.copy2(SUB / "Recommendation_to_Risk_Committee.pdf", SUB / "Recommendation.pdf")

    sql_names = ["00_schema.sql", "01_ingest.sql", "02_stage1_validation.sql", "03_stage2_analytics.sql"]
    chunks = ["-- Project Ekatra consolidated MySQL 8 solution.\n-- Run from the project root after python run_project.py.\n-- Generated from the staged, documented SQL implementation.\n"]
    for name in sql_names:
        body = (ROOT / "sql" / name).read_text(encoding="utf-8").rstrip()
        chunks.append(f"\n\n-- ===== BEGIN {name} =====\n{body}\n-- ===== END {name} =====")
    (SUB / "MeridianCrest_Solution.sql").write_text("\n".join(chunks) + "\n", encoding="utf-8")
    make_solution_pdf()
    print(f"Created six requested deliverables; Stage 2 Results CSVs: {len(stage2)}")


if __name__ == "__main__":
    main()
