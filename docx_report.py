from docx import Document
from docx.shared import Inches, Pt, RGBColor, Emu
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from kpi_engine import calculate_oee_metrics, calculate_target_status, daily_oee_summary, detect_carry_over
from config import OEE_TARGETS, MACHINE_NAMES

# Dark theme palette
DARK = RGBColor(0x11, 0x11, 0x14)
GRAY = RGBColor(0x1b, 0x1b, 0x1f)
CREAM = RGBColor(0xed, 0xed, 0xe9)
CREAM2 = RGBColor(0xd4, 0xd4, 0xce)
RED = RGBColor(0xe6, 0x30, 0x30)
CYAN = RGBColor(0x00, 0xd9, 0xff)
AMBER = RGBColor(0xf5, 0x9e, 0x0b)
GREEN = RGBColor(0x10, 0xb9, 0x81)
WHITE = RGBColor(0xf5, 0xf5, 0xf5)
BODY = RGBColor(0x4a, 0x4a, 0x45)
BODY_LIGHT = RGBColor(0x6a, 0x6a, 0x65)


def _set_cell_shading(cell, color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    from docx.oxml import OxmlElement
    shading = OxmlElement("w:shd")
    shading.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill", color)
    shading.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "clear")
    tcPr.append(shading)


def _add_styled_table(doc, headers, rows, risk_col=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"

    hdr = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        cell.text = str(h)
        _set_cell_shading(cell, "e63030")
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(8)
                run.font.color.rgb = WHITE
                run.font.name = "Calibri"

    for ri, row_data in enumerate(rows):
        row = table.rows[ri + 1]
        bg = "1b1b1f" if ri % 2 == 1 else "111114"
        for ci, val in enumerate(row_data):
            cell = row.cells[ci]
            cell.text = str(val)
            _set_cell_shading(cell, bg)
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.size = Pt(8)
                    run.font.color.rgb = CREAM
                    run.font.name = "Calibri"
                    if risk_col is not None and ci == risk_col:
                        if str(val) == "CRITICAL":
                            run.font.color.rgb = RED
                            run.bold = True
                        elif str(val) == "HIGH RISK":
                            run.font.color.rgb = AMBER
                            run.bold = True

    return table


def generate_report(oee_df, comp_df, start_date: str, end_date: str, filepath: str):
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10)
    style.font.color.rgb = BODY
    style.paragraph_format.space_after = Pt(4)

    title = doc.add_heading("SMT KPI REPORT", level=0)
    for run in title.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RED
        run.font.size = Pt(20)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(f"PERIOD: {start_date} — {end_date}")
    run.font.name = "Calibri"
    run.font.size = Pt(10)
    run.font.color.rgb = BODY_LIGHT

    doc.add_paragraph("\u2500" * 60)

    metrics = calculate_oee_metrics(oee_df)
    heading = doc.add_heading("// KPI OVERVIEW", level=1)
    for run in heading.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RED

    summary_headers = ["METRIC", "VALUE", "TARGET", "STATUS"]
    summary_rows = [
        ("OEE", f"{metrics['oee']:.2f}%", f"{OEE_TARGETS['oee']*100:.1f}%",
         calculate_target_status(metrics['oee'], "oee")),
        ("AVAILABILITY", f"{metrics['availability']:.2f}%", f"{OEE_TARGETS['availability']*100:.1f}%",
         calculate_target_status(metrics['availability'], "availability")),
        ("PERFORMANCE", f"{metrics['performance']:.2f}%", f"{OEE_TARGETS['performance']*100:.1f}%",
         calculate_target_status(metrics['performance'], "performance")),
        ("QUALITY", f"{metrics['quality']:.2f}%", f"{OEE_TARGETS['quality']*100:.1f}%",
         calculate_target_status(metrics['quality'], "quality")),
    ]
    _add_styled_table(doc, summary_headers, summary_rows)

    table = doc.tables[-1]
    for ri in range(1, len(summary_rows) + 1):
        cell = table.rows[ri].cells[1]
        for p in cell.paragraphs:
            for run in p.runs:
                val_str = run.text.replace("%", "")
                try:
                    val = float(val_str)
                except ValueError:
                    continue
                metric = summary_rows[ri - 1][0].lower()
                status = calculate_target_status(val, metric)
                if status == "CRITICAL":
                    run.font.color.rgb = RED
                    run.bold = True
                elif status == "WARNING":
                    run.font.color.rgb = AMBER
                else:
                    run.font.color.rgb = GREEN

    p_spacer = doc.add_paragraph("")
    p_spacer.paragraph_format.space_after = Pt(2)

    heading2 = doc.add_heading("// DAILY OVERVIEW", level=1)
    for run in heading2.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RED

    daily = daily_oee_summary(oee_df)
    if not daily.empty:
        d_headers = ["DATE", "OEE %", "AVAIL %", "PERF %", "QUAL %", "BOARDS", "OUTPUT", "PPM"]
        d_rows = []
        for _, row in daily.iterrows():
            d_rows.append((
                str(row.get("ShiftDate", "")),
                f'{row.get("oee", 0):.2f}',
                f'{row.get("availability", 0):.2f}',
                f'{row.get("performance", 0):.2f}',
                f'{row.get("quality", 0):.2f}',
                row.get("total_boards", 0),
                row.get("total_output", 0),
                row.get("defect_ppm", 0),
            ))
        _add_styled_table(doc, d_headers, d_rows)

        table2 = doc.tables[-1]
        for ri in range(1, len(d_rows) + 1):
            cell_ppm = table2.rows[ri].cells[-1]
            for p in cell_ppm.paragraphs:
                for run in p.runs:
                    try:
                        ppm_val = int(run.text)
                        if ppm_val > 10000:
                            run.font.color.rgb = RED
                            run.bold = True
                        elif ppm_val > 2000:
                            run.font.color.rgb = AMBER
                    except ValueError:
                        pass
                    run.font.name = "Calibri"

    p_spacer2 = doc.add_paragraph("")
    p_spacer2.paragraph_format.space_after = Pt(2)

    heading3 = doc.add_heading("// ADDITIONAL KPI", level=1)
    for run in heading3.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RED

    p_total = doc.add_paragraph()
    run = p_total.add_run(f"Total produced: {metrics['total_boards']:,} boards")
    run.font.size = Pt(10)
    run.font.color.rgb = CYAN
    run.font.name = "Calibri"
    run.bold = True

    p_output = doc.add_paragraph()
    run = p_output.add_run(f"Total Output: {metrics['total_output']:,}")
    run.font.size = Pt(10)
    run.font.color.rgb = CYAN
    run.font.name = "Calibri"

    ppm_color = RED if metrics["defect_ppm"] > 10000 else (AMBER if metrics["defect_ppm"] > 2000 else GREEN)
    p_ppm = doc.add_paragraph()
    run = p_ppm.add_run(f"Defect PPM: {metrics['defect_ppm']}")
    run.font.size = Pt(10)
    run.font.color.rgb = ppm_color
    run.font.name = "Calibri"
    run.bold = True

    p_ng = doc.add_paragraph()
    run = p_ng.add_run(f"Total NG: {metrics['total_ng']}")
    run.font.size = Pt(10)
    run.font.color.rgb = AMBER
    run.font.name = "Calibri"

    doc.add_paragraph("\u2500" * 60)

    heading4 = doc.add_heading("// COMPONENT ANALYSIS \u2014 CARRY-OVER", level=1)
    for run in heading4.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = RED

    carry = detect_carry_over(comp_df)
    if not carry.empty:
        c_headers = ["PART NO", "SLOT", "MACHINE", "DAYS", "RISK"]
        c_rows = []
        for _, row in carry.iterrows():
            c_rows.append((
                row.get("PartNo", ""),
                row.get("FeederSlot", ""),
                MACHINE_NAMES.get(str(row.get("Machine", "")), str(row.get("Machine", ""))),
                int(row.get("CarryOverDays", 0)),
                row.get("Risk", ""),
            ))
        _add_styled_table(doc, c_headers, c_rows, risk_col=4)

        doc.add_paragraph("")
        heading5 = doc.add_heading("RECOMMENDATIONS", level=2)
        for run in heading5.runs:
            run.font.name = "Calibri"
            run.font.color.rgb = BODY

        critical = carry[carry["Risk"] == "CRITICAL"]
        for _, row in critical.iterrows():
            p = doc.add_paragraph()
            run = p.add_run(f"\u275a {row.get('PartNo', '')} (Slot {row.get('FeederSlot', '')})")
            run.bold = True
            run.font.color.rgb = RED
            run.font.name = "Calibri"
            run2 = p.add_run(f" \u2014 {int(row.get('CarryOverDays', 0))} days carry-over, intervention required.")
            run2.font.color.rgb = BODY
            run2.font.name = "Calibri"

        high = carry[carry["Risk"] == "HIGH RISK"]
        for _, row in high.iterrows():
            p = doc.add_paragraph()
            run = p.add_run(f"\u275a {row.get('PartNo', '')} (Slot {row.get('FeederSlot', '')})")
            run.bold = True
            run.font.color.rgb = AMBER
            run.font.name = "Calibri"
            run2 = p.add_run(f" \u2014 {int(row.get('CarryOverDays', 0))} days carry-over, check recommended.")
            run2.font.color.rgb = BODY
            run2.font.name = "Calibri"
    else:
        p = doc.add_paragraph("No carry-over components in this period.")
        for run in p.runs:
            run.font.color.rgb = BODY
            run.font.name = "Calibri"

    doc.save(filepath)
    print(f"  DOCX saved: {filepath}")
