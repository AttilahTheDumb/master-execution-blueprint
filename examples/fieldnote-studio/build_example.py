#!/usr/bin/env python3
"""Build a fictional, evidence-labelled execution blueprint example."""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
XLSX_PATH = ROOT / "fieldnote-financial-model.xlsx"
DOCX_PATH = ROOT / "fieldnote-execution-blueprint.docx"
VERIFY_PATH = ROOT / "verification.json"

DATE_LABEL = "21 August 2026"
INK = "1C1C1C"
STONE = "595959"
ACCENT = "1E3A5F"
TINT = "E9EEF4"
SURFACE = "F0EDE8"
WHITE = "FFFFFF"

SCENARIOS = {
    "Downside": {
        "projects": [0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 2, 3],
        "marketing": [500] * 6 + [750] * 6,
        "founder_cash": [0] * 3 + [1500] * 3 + [2250] * 6,
    },
    "Base": {
        "projects": [0, 1, 1, 2, 2, 2, 3, 3, 3, 3, 4, 4],
        "marketing": [500] * 3 + [1000] * 3 + [1500] * 6,
        "founder_cash": [0] * 3 + [2000] * 3 + [3000] * 6,
    },
    "Upside": {
        "projects": [1, 1, 2, 2, 3, 3, 4, 4, 4, 5, 5, 5],
        "marketing": [1000] * 3 + [1500] * 3 + [2500] * 6,
        "founder_cash": [0] * 2 + [2500] * 4 + [4000] * 6,
    },
}

PRICE = 3500
DIRECT_PER_PROJECT = 650
CAPACITY = 3
OVER_CAPACITY_SURCHARGE = 500
OPENING_CASH = 25000
FOUNDER_ECONOMIC_COMP = 4000
SOFTWARE = 350
ADMIN = 300


def money(value: float) -> str:
    return f"£{value:,.0f}"


def calculate(name: str, data: dict) -> dict:
    months = []
    cash = OPENING_CASH
    for i, projects in enumerate(data["projects"]):
        revenue = projects * PRICE
        base_direct = projects * DIRECT_PER_PROJECT
        surcharge = max(projects - CAPACITY, 0) * OVER_CAPACITY_SURCHARGE
        direct = base_direct + surcharge
        contribution = revenue - direct
        marketing = data["marketing"][i]
        founder_cash = data["founder_cash"][i]
        founder_deferred = FOUNDER_ECONOMIC_COMP - founder_cash
        operating_profit = revenue - direct - SOFTWARE - marketing - ADMIN - FOUNDER_ECONOMIC_COMP
        net_cash = revenue - direct - SOFTWARE - marketing - ADMIN - founder_cash
        opening = cash
        cash += net_cash
        months.append({
            "month": i + 1,
            "projects": projects,
            "price": PRICE,
            "revenue": revenue,
            "base_direct": base_direct,
            "surcharge": surcharge,
            "direct": direct,
            "contribution": contribution,
            "software": SOFTWARE,
            "marketing": marketing,
            "admin": ADMIN,
            "founder_expense": FOUNDER_ECONOMIC_COMP,
            "founder_cash": founder_cash,
            "founder_deferred": founder_deferred,
            "operating_profit": operating_profit,
            "net_cash": net_cash,
            "opening_cash": opening,
            "closing_cash": cash,
        })
    total_revenue = sum(m["revenue"] for m in months)
    total_direct = sum(m["direct"] for m in months)
    total_contribution = sum(m["contribution"] for m in months)
    summary = {
        "scenario": name,
        "projects": sum(m["projects"] for m in months),
        "revenue": total_revenue,
        "direct_cost": total_direct,
        "contribution": total_contribution,
        "contribution_margin": total_contribution / total_revenue if total_revenue else 0,
        "marketing": sum(m["marketing"] for m in months),
        "founder_expense": sum(m["founder_expense"] for m in months),
        "founder_cash": sum(m["founder_cash"] for m in months),
        "founder_deferred": sum(m["founder_deferred"] for m in months),
        "operating_profit": sum(m["operating_profit"] for m in months),
        "net_cash_flow": sum(m["net_cash"] for m in months),
        "ending_cash": months[-1]["closing_cash"],
        "minimum_cash": min(m["closing_cash"] for m in months),
        "months": months,
    }
    assert abs(summary["ending_cash"] - (OPENING_CASH + summary["net_cash_flow"])) < 0.001
    assert abs(summary["founder_deferred"] - (summary["founder_expense"] - summary["founder_cash"])) < 0.001
    return summary


RESULTS = {name: calculate(name, data) for name, data in SCENARIOS.items()}


def style_sheet(ws) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 28
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor=ACCENT)
        cell.font = Font(color=WHITE, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    widths = [10, 10, 12, 14, 14, 16, 15, 15, 12, 12, 11, 17, 15, 18, 17, 14, 14, 14]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top")
            cell.border = Border(bottom=Side(style="hair", color="D9D9D9"))


def build_workbook() -> None:
    wb = Workbook()
    wb.remove(wb.active)
    assumptions = wb.create_sheet("Assumptions")
    assumptions.append(["Input", "Value", "Unit / convention", "Evidence class", "Validation"])
    assumption_rows = [
        ["Price per sprint", PRICE, "GBP, ex VAT", "Assumption", "Secure two paid pilot commitments"],
        ["Direct cost per sprint", DIRECT_PER_PROJECT, "GBP", "Estimate", "Track actual project inputs"],
        ["Founder monthly capacity", CAPACITY, "sprints", "Assumption", "Time first three deliveries"],
        ["Over-capacity surcharge", OVER_CAPACITY_SURCHARGE, "GBP per sprint above capacity", "Estimate", "Obtain associate quote"],
        ["Opening cash", OPENING_CASH, "GBP", "Assumption", "Confirm bank balance"],
        ["Founder economic compensation", FOUNDER_ECONOMIC_COMP, "GBP per month", "Planning convention", "Professional accounting review"],
        ["Software", SOFTWARE, "GBP per month", "Estimate", "Confirm supplier pricing"],
        ["Admin / insurance", ADMIN, "GBP per month", "Estimate", "Obtain quotes"],
    ]
    for row in assumption_rows:
        assumptions.append(row)
    assumptions.column_dimensions["A"].width = 34
    assumptions.column_dimensions["B"].width = 16
    assumptions.column_dimensions["C"].width = 30
    assumptions.column_dimensions["D"].width = 20
    assumptions.column_dimensions["E"].width = 40
    style_sheet(assumptions)

    headers = [
        "Month", "Projects", "Price", "Revenue", "Base direct cost", "Capacity surcharge",
        "Total direct cost", "Contribution", "Software", "Marketing", "Admin",
        "Founder comp expense", "Founder cash pay", "Deferred comp movement",
        "Operating profit", "Net cash flow", "Opening cash", "Closing cash",
    ]
    for name, data in SCENARIOS.items():
        ws = wb.create_sheet(name)
        ws.append(headers)
        for idx in range(12):
            r = idx + 2
            ws.append([
                idx + 1,
                data["projects"][idx],
                "=Assumptions!$B$2",
                f"=B{r}*C{r}",
                f"=B{r}*Assumptions!$B$3",
                f"=MAX(B{r}-Assumptions!$B$4,0)*Assumptions!$B$5",
                f"=E{r}+F{r}",
                f"=D{r}-G{r}",
                "=Assumptions!$B$8",
                data["marketing"][idx],
                "=Assumptions!$B$9",
                "=Assumptions!$B$7",
                data["founder_cash"][idx],
                f"=L{r}-M{r}",
                f"=D{r}-G{r}-I{r}-J{r}-K{r}-L{r}",
                f"=D{r}-G{r}-I{r}-J{r}-K{r}-M{r}",
                "=Assumptions!$B$6" if idx == 0 else f"=R{r-1}",
                f"=Q{r}+P{r}",
            ])
        total_row = 14
        ws.cell(total_row, 1, "12-month total / ending")
        for col in (2, *range(4, 17)):
            letter = get_column_letter(col)
            ws.cell(total_row, col, f"=SUM({letter}2:{letter}13)")
        # Unit price across the year is weighted by completed projects.
        ws.cell(total_row, 3, "=IF(B14=0,0,D14/B14)")
        ws.cell(total_row, 17, "=Q2")
        ws.cell(total_row, 18, "=R13")
        for cell in ws[total_row]:
            cell.fill = PatternFill("solid", fgColor=TINT)
            cell.font = Font(bold=True, color=INK)
        for row in ws.iter_rows(min_row=2, min_col=3, max_col=18):
            for cell in row:
                cell.number_format = '£#,##0;[Red]-£#,##0'
        style_sheet(ws)

    summary = wb.create_sheet("Summary", 0)
    summary.append(["Scenario", "Projects", "Revenue", "Direct cost", "Contribution margin", "Founder cash pay", "Deferred founder comp", "Operating profit", "Ending cash", "Minimum cash"])
    for row_idx, name in enumerate(["Downside", "Base", "Upside"], 2):
        summary.append([
            name,
            f"='{name}'!B14",
            f"='{name}'!D14",
            f"='{name}'!G14",
            f"=IF(C{row_idx}=0,0,(C{row_idx}-D{row_idx})/C{row_idx})",
            f"='{name}'!M14",
            f"='{name}'!N14",
            f"='{name}'!O14",
            f"='{name}'!R14",
            f"=MIN('{name}'!R2:R13)",
        ])
    style_sheet(summary)
    summary.column_dimensions["A"].width = 16
    for col in ["B", "C", "D", "F", "G", "H", "I", "J"]:
        summary.column_dimensions[col].width = 18
    summary.column_dimensions["E"].width = 22
    for row in summary.iter_rows(min_row=2, min_col=3, max_col=4):
        for cell in row:
            cell.number_format = '£#,##0;[Red]-£#,##0'
    for row in summary.iter_rows(min_row=2, min_col=6, max_col=10):
        for cell in row:
            cell.number_format = '£#,##0;[Red]-£#,##0'
    for cell in summary["E"][1:]:
        cell.number_format = "0.0%"

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(XLSX_PATH)


def shade_cell(cell, colour: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), colour)


def set_cell_margins(cell, top=120, start=140, bottom=120, end=140) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def remove_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = borders.find(qn(f"w:{edge}"))
        if tag is None:
            tag = OxmlElement(f"w:{edge}")
            borders.append(tag)
        tag.set(qn("w:val"), "nil")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    repeat = OxmlElement("w:tblHeader")
    repeat.set(qn("w:val"), "true")
    tr_pr.append(repeat)


def add_field(paragraph, instruction: str, fallback: str = "") -> None:
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = fallback
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for node in (begin, instr, separate, text, end):
        run._r.append(node)


def set_keep_with_next(paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.append(OxmlElement("w:keepNext"))


def add_rich_heading(doc, italic_lead: str, regular: str, level: int = 2):
    p = doc.add_paragraph(style=f"Heading {level}")
    r = p.add_run(italic_lead)
    r.italic = True
    p.add_run(regular)
    set_keep_with_next(p)
    return p


def add_drop_paragraph(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(9)
    first, rest = text[0], text[1:]
    r = p.add_run(first)
    r.font.name = "Georgia"
    r.font.size = Pt(28)
    r.font.color.rgb = RGBColor.from_string(ACCENT)
    r.bold = True
    p.add_run(rest)
    return p


def add_callout(doc, label: str, text: str, colour: str = TINT):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(table)
    cell = table.cell(0, 0)
    shade_cell(cell, colour)
    set_cell_margins(cell, 160, 190, 160, 190)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    lead = p.add_run(label.upper() + "  ")
    lead.bold = True
    lead.font.color.rgb = RGBColor.from_string(ACCENT)
    p.add_run(text)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def add_pull_quote(doc, text: str):
    table = doc.add_table(rows=1, cols=1)
    remove_table_borders(table)
    cell = table.cell(0, 0)
    shade_cell(cell, SURFACE)
    set_cell_margins(cell, 220, 260, 220, 260)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.italic = True
    r.font.name = "Georgia"
    r.font.size = Pt(16)
    r.font.color.rgb = RGBColor.from_string(ACCENT)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)


def add_stat_cards(doc, cards: list[tuple[str, str]]):
    table = doc.add_table(rows=1, cols=len(cards))
    remove_table_borders(table)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx, (value, label) in enumerate(cards):
        cell = table.cell(0, idx)
        shade_cell(cell, TINT if idx % 2 == 0 else SURFACE)
        set_cell_margins(cell, 170, 120, 170, 120)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(value)
        r.bold = True
        r.font.name = "Georgia"
        r.font.size = Pt(18)
        r.font.color.rgb = RGBColor.from_string(ACCENT)
        p2 = cell.add_paragraph(label)
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for rr in p2.runs:
            rr.font.size = Pt(8.5)
            rr.font.color.rgb = RGBColor.from_string(STONE)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)


def add_table(doc, headers: list[str], rows: list[list[str]], widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, text in enumerate(headers):
        cell = hdr.cells[i]
        shade_cell(cell, ACCENT)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(WHITE)
        r.font.size = Pt(8.5)
    for row_idx, values in enumerate(rows):
        cells = table.add_row().cells
        for i, text in enumerate(values):
            if row_idx % 2:
                shade_cell(cells[i], "F7F7F5")
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(text))
            r.font.size = Pt(8.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def add_action_box(doc, rows: list[list[str]]):
    add_table(doc, ["Action", "Owner", "Deadline", "Evidence of completion"], rows)


def start_chapter(doc, numeral: str, title: str, lead: str):
    doc.add_page_break()
    p = doc.add_paragraph(style="Chapter Number")
    p.add_run(numeral)
    h = doc.add_paragraph(title, style="Heading 1")
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_drop_paragraph(doc, lead)


def build_document() -> None:
    base = RESULTS["Base"]
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(22)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(22)
    section.right_margin = Mm(22)
    section.header_distance = Mm(9)
    section.footer_distance = Mm(9)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(INK)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.16
    for level, size in ((1, 21), (2, 14), (3, 11.5)):
        style = styles[f"Heading {level}"]
        style.font.name = "Georgia"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string(ACCENT if level < 3 else INK)
        style.font.bold = level != 2
        style.paragraph_format.space_before = Pt(14 if level > 1 else 18)
        style.paragraph_format.space_after = Pt(7)
        style.paragraph_format.keep_with_next = True
    chapter = styles.add_style("Chapter Number", 1)
    chapter.font.name = "Georgia"
    chapter.font.size = Pt(30)
    chapter.font.color.rgb = RGBColor.from_string(ACCENT)
    chapter.font.bold = True
    chapter.paragraph_format.space_after = Pt(4)
    chapter.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    source = styles.add_style("Source Note", 1)
    source.font.name = "Arial"
    source.font.size = Pt(8)
    source.font.color.rgb = RGBColor.from_string(STONE)

    header = section.header
    hp = header.paragraphs[0]
    hp.text = ""
    ht = header.add_table(rows=1, cols=3, width=Inches(6.5))
    remove_table_borders(ht)
    labels = ["FIELDNOTE STUDIO", "EXECUTION BLUEPRINT", "EXAMPLE · 21 AUG 2026"]
    aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT]
    for cell, label, align in zip(ht.rows[0].cells, labels, aligns):
        p = cell.paragraphs[0]
        p.alignment = align
        r = p.add_run(label)
        r.font.name = "Arial"
        r.font.size = Pt(7.5)
        r.bold = True
        r.font.color.rgb = RGBColor.from_string(STONE)

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.text = ""
    ft = footer.add_table(rows=1, cols=3, width=Inches(6.5))
    remove_table_borders(ft)
    left = ft.cell(0, 0).paragraphs[0]
    left.add_run("FICTIONAL DEMONSTRATION").font.size = Pt(7.5)
    centre = ft.cell(0, 1).paragraphs[0]
    centre.alignment = WD_ALIGN_PARAGRAPH.CENTER
    centre.add_run("PAGE ").font.size = Pt(7.5)
    add_field(centre, " PAGE ", "1")
    centre.add_run(" OF ").font.size = Pt(7.5)
    add_field(centre, " NUMPAGES ", "1")
    right = ft.cell(0, 2).paragraphs[0]
    right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    right.add_run("FIELDNOTE STUDIO").font.size = Pt(7.5)
    for row in ft.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.color.rgb = RGBColor.from_string(STONE)

    # Title page
    doc.add_paragraph().paragraph_format.space_after = Pt(54)
    eyebrow = doc.add_paragraph("MASTER EXECUTION BLUEPRINT")
    eyebrow.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = eyebrow.runs[0]
    rr.bold = True
    rr.font.size = Pt(9)
    rr.font.color.rgb = RGBColor.from_string(ACCENT)
    title = doc.add_paragraph("Fieldnote Studio")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = title.runs[0]
    tr.font.name = "Georgia"
    tr.font.size = Pt(34)
    tr.font.color.rgb = RGBColor.from_string(INK)
    subtitle = doc.add_paragraph("A decision-grade launch plan for a productised research service")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sr = subtitle.runs[0]
    sr.italic = True
    sr.font.name = "Georgia"
    sr.font.size = Pt(15)
    sr.font.color.rgb = RGBColor.from_string(STONE)
    doc.add_paragraph().paragraph_format.space_after = Pt(52)
    add_callout(doc, "Evidence status", "Fictional demonstration. Every market, price and conversion statement is an assumption to validate; no external market fact is asserted.", SURFACE)
    for line in ["Prepared 21 August 2026", "United Kingdom · GBP · figures exclude VAT and tax", "Version 0.1 · Demonstration"]:
        p = doc.add_paragraph(line)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.runs[0].font.size = Pt(9)
        p.runs[0].font.color.rgb = RGBColor.from_string(STONE)

    # Contents
    doc.add_page_break()
    doc.add_paragraph("Contents", style="Heading 1")
    p = doc.add_paragraph()
    add_field(p, ' TOC \\o "1-2" \\h \\z \\u ', "Open in Word and update fields to populate the table of contents.")
    doc.add_paragraph("TOC page references are Word fields and may require an update when the file is opened.", style="Source Note")

    # Executive summary
    doc.add_page_break()
    doc.add_paragraph("Executive Decision Summary", style="Heading 1")
    add_drop_paragraph(doc, "Launch a tightly bounded 60-day pilot—not the fully scaled business. The plan authorises two paid sprints at £3,500 each, founder-led delivery and no permanent hire until demand, contribution margin and capacity are evidenced.")
    add_stat_cards(doc, [("£3,500", "ASSUMED PRICE / SPRINT"), ("2", "PAID PILOTS REQUIRED"), ("60 days", "VALIDATION WINDOW")])
    add_rich_heading(doc, "The ", "decision")
    doc.add_paragraph("Proceed only as an evidence-generating pilot. The offer is commercially plausible on paper, but the price, demand and collection assumptions are unverified. The first objective is not Year 1 growth; it is proving that two independent buyers will pay and complete the engagement.")
    add_callout(doc, "Decision", "Authorise a maximum £2,000 pilot acquisition budget and two concurrent paid sprints. Do not hire, lease premises or commit to annual software until the demand and margin triggers pass.")
    add_rich_heading(doc, "What ", "the model says")
    doc.add_paragraph(f"The base case assumes {base['projects']} sprints and {money(base['revenue'])} revenue. It produces {money(base['operating_profit'])} operating profit after recognising {money(base['founder_expense'])} of founder compensation, while cash ends at {money(base['ending_cash'])}. The difference is material: only {money(base['founder_cash'])} is paid, leaving {money(base['founder_deferred'])} as a planning accrual requiring professional review.")
    add_pull_quote(doc, "The launch earns permission to continue only by converting assumptions into paid evidence.")
    add_action_box(doc, [
        ["Secure two paid pilot commitments", "Founder", "Within 60 days", "Signed scope and deposit received"],
        ["Measure delivery cost and founder hours", "Founder", "After each sprint", "Completed project margin sheet"],
        ["Review pass/fail triggers", "Founder + adviser", "Day 60", "Recorded launch, revise or stop decision"],
    ])

    # Chapter I
    start_chapter(doc, "I", "Purpose & Strategic Thesis", "Fieldnote exists to turn vague customer uncertainty into one decision a small brand can act on within ten working days.")
    add_rich_heading(doc, "The ", "problem hypothesis")
    doc.add_paragraph("The assumed buyer is a UK direct-to-consumer founder facing a consequential choice—positioning, pricing, retention or launch sequencing—without enough structured customer evidence to decide confidently. This is a hypothesis, not a verified market fact.")
    add_rich_heading(doc, "The ", "offer thesis")
    doc.add_paragraph("A fixed-scope sprint reduces buying friction: one decision brief, five customer interviews, synthesis, a decision workshop and an evidence register. The productised boundary is intended to make value, timing and delivery capacity legible.")
    add_callout(doc, "Assumption", "A-01: at least two independent buyers will pay £3,500 for this scope. Confidence is low until deposits are received.", SURFACE)
    add_rich_heading(doc, "What ", "is deliberately excluded")
    doc.add_paragraph("No broad strategy retainer, software platform, permanent research team or multi-market expansion is authorised. Those would add operating complexity before demand is proven.")
    add_action_box(doc, [["Finalise one-page scope and exclusions", "Founder", "Day 3", "Buyer-ready PDF with fixed deliverables"], ["Build a list of 30 qualified prospects", "Founder", "Day 7", "Named prospect sheet with trigger event"]])

    # Chapter II
    start_chapter(doc, "II", "Market Evidence & Offer", "Every commercial statement in this example is intentionally exposed as an assumption so the pilot can test it rather than repeat it as fact.")
    add_rich_heading(doc, "The ", "assumption register")
    add_table(doc, ["ID", "Planning input", "Confidence", "Validation"], [
        ["A-01", "£3,500 price", "Low", "Two paid commitments"],
        ["A-02", "£650 direct cost", "Medium", "Actual project ledger"],
        ["A-03", "Three sprints/month capacity", "Medium", "Time first three deliveries"],
        ["A-04", "Same-month collection", "Low", "Deposit and debtor-day tracking"],
    ])
    add_rich_heading(doc, "The ", "minimum offer")
    add_table(doc, ["Component", "Included", "Boundary"], [
        ["Decision framing", "90-minute founder session", "One named business decision"],
        ["Customer evidence", "Five remote interviews", "Client recruits or approves incentives"],
        ["Synthesis", "Evidence map and recommendation", "No full brand or product redesign"],
        ["Decision workshop", "90-minute working session", "One revision round"],
    ])
    add_callout(doc, "Evidence gap", "No customer interviews, competitor pricing checks or paid conversion data are included in this fictional example. A real blueprint would research or cite them before treating the offer as validated.")
    add_action_box(doc, [["Run five problem interviews before paid acquisition scales", "Founder", "Day 14", "Interview notes and claim ledger"], ["Test £3,500 without discounting the first proposal", "Founder", "First proposal", "Accepted, rejected or negotiated outcome"]])

    # Chapter III
    start_chapter(doc, "III", "Go-to-Market System", "The launch channel is founder-led outbound because it produces direct objections and buying evidence faster than a broad content programme.")
    add_rich_heading(doc, "The ", "60-day sequence")
    add_table(doc, ["Phase", "Days", "Action", "Evidence produced"], [
        ["Frame", "1–7", "Offer page, prospect list, outreach script", "30 qualified accounts"],
        ["Converse", "8–21", "Problem interviews and direct outreach", "Objection and language ledger"],
        ["Sell", "15–35", "Proposals with 50% deposit", "Two paid commitments"],
        ["Deliver", "22–50", "Run two sprints", "Margin, hours and outcome evidence"],
        ["Decide", "51–60", "Evaluate triggers", "Continue, revise or stop record"],
    ])
    add_pull_quote(doc, "The first channel must maximise learning per conversation, not impressions per week.")
    add_rich_heading(doc, "Channel ", "economics")
    doc.add_paragraph("The base model allows £500–£1,500 monthly marketing spend, but the pilot caps acquisition spend at £2,000 until two deposits are received. Any paid channel must be evaluated against contribution after direct delivery costs, not topline revenue.")
    add_callout(doc, "Stop condition", "If 30 qualified prospects produce fewer than five substantive conversations, pause spend and revise the segment or trigger event before adding volume.", SURFACE)
    add_action_box(doc, [["Send 30 tailored approaches", "Founder", "Day 14", "CRM activity and reply data"], ["Record every objection using fixed categories", "Founder", "Ongoing", "Weekly objection ledger"], ["Issue no more than five proposals before review", "Founder", "Day 35", "Proposal outcomes and reasons"]])

    # Chapter IV
    start_chapter(doc, "IV", "Operating Model & Governance", "The operating model remains founder-led until recurring demand exceeds the founder's verified delivery capacity.")
    add_rich_heading(doc, "The ", "delivery system")
    add_table(doc, ["Stage", "Owner", "Control", "Failure signal"], [
        ["Decision framing", "Founder", "Signed decision question", "Scope contains multiple decisions"],
        ["Recruitment", "Client + founder", "Approved participant criteria", "Low-fit participants"],
        ["Interviews", "Founder", "Interview guide and consent", "Repeated leading questions"],
        ["Synthesis", "Founder", "Claim-to-evidence matrix", "Recommendation lacks traceable evidence"],
        ["Workshop", "Founder", "Decision and action record", "No owner or deadline"],
    ])
    add_rich_heading(doc, "Founder ", "compensation")
    doc.add_paragraph("The model recognises £4,000 per month as an economic founder-compensation convention but pays less cash in the first year. This is not a legal or accounting conclusion. Any deferred amount requires jurisdiction-specific professional review and explicit authority before it becomes a liability or repayment promise.")
    add_callout(doc, "Control", "No associate is retained until at least three paid sprints per month are booked for two consecutive months and project-level contribution remains at or above 70%.")
    add_action_box(doc, [["Create a project margin sheet", "Founder", "Before first delivery", "Template records cash cost and hours"], ["Review compensation treatment", "Accountant", "Before first payroll or accrual", "Written treatment and approval"]])

    # Chapter V
    start_chapter(doc, "V", "Financial Model & Cash", "The model is a driver-based planning instrument, not evidence that customers will arrive.")
    add_rich_heading(doc, "The ", "scenario range")
    rows = []
    for name in ("Downside", "Base", "Upside"):
        r = RESULTS[name]
        rows.append([name, str(r["projects"]), money(r["revenue"]), f"{r['contribution_margin']:.1%}", money(r["operating_profit"]), money(r["ending_cash"])])
    add_table(doc, ["Scenario", "Sprints", "Revenue", "Contribution margin", "Operating profit", "Ending cash"], rows)
    add_rich_heading(doc, "Why ", "profit and cash differ")
    doc.add_paragraph(f"In the base case the plan recognises {money(base['founder_expense'])} of founder compensation but pays {money(base['founder_cash'])} in cash. This leaves {money(base['founder_deferred'])} as the difference between the planning expense and cash paid. The closing cash figure is therefore not proof that the venture can freely distribute the balance.")
    add_stat_cards(doc, [(money(base["revenue"]), "BASE REVENUE"), (money(base["operating_profit"]), "BASE OPERATING PROFIT"), (money(base["ending_cash"]), "BASE ENDING CASH")])
    add_callout(doc, "Model boundary", "Receipts are assumed to arrive in the same month as delivery. Tax, VAT, bad debt and capital expenditure are excluded. A real launch must add those cash-timing effects.", SURFACE)
    add_rich_heading(doc, "Reconciliation ", "checks")
    doc.add_paragraph("Revenue equals price × completed sprints. Direct cost includes £650 per sprint plus £500 for each monthly sprint above the founder's three-sprint capacity. Closing cash equals opening cash plus cumulative net cash flow. Scenario changes arise from project volume, marketing spend and founder cash pay.")
    add_action_box(doc, [["Confirm opening cash", "Founder", "Before launch", "Bank balance"], ["Replace assumed costs with quotes", "Founder", "Day 14", "Supplier and contractor evidence"], ["Update model with actual deposits and debtor days", "Founder", "Weekly", "Cash forecast reconciled to bank"]])

    # Chapter VI
    start_chapter(doc, "VI", "Roadmap, Risks & Decision Triggers", "The blueprint is governed by thresholds that change action, not by optimism about the annual forecast.")
    add_rich_heading(doc, "The ", "critical triggers")
    add_table(doc, ["Decision", "Pass condition", "If pass", "If fail", "Source / deadline"], [
        ["Continue the offer", "≥2 paid commitments within 60 days", "Complete pilots and continue founder-led sales", "Stop paid acquisition; revise segment or offer", "CRM + deposits · Day 60"],
        ["Preserve unit economics", "Project contribution margin ≥70%", "Retain scope and price", "Raise price, narrow scope or stop", "Project margin sheet · after each sprint"],
        ["Add associate capacity", "≥3 booked sprints/month for 2 months", "Trial associate within £1,000/sprint cap", "Remain founder-led", "CRM + capacity log · monthly"],
        ["Protect liquidity", "90-day minimum forecast cash ≥£15,000", "Continue approved spend", "Freeze discretionary spend and founder pay increase", "Cash forecast · weekly"],
    ])
    add_rich_heading(doc, "The ", "90-day roadmap")
    add_table(doc, ["Milestone", "Due", "Dependency", "Done means"], [
        ["Offer ready", "Day 3", "Decision scope fixed", "Scope, exclusions and price published privately"],
        ["Prospect evidence", "Day 14", "30-account list", "Five substantive buyer conversations"],
        ["Commercial proof", "Day 35", "Proposals issued", "Two signed pilots and deposits"],
        ["Delivery proof", "Day 50", "Participants recruited", "Two completed sprints and margin sheets"],
        ["Scale decision", "Day 60", "Trigger data complete", "Written continue, revise or stop decision"],
        ["Operating review", "Day 90", "Actuals in model", "Forecast, capacity and compensation updated"],
    ])
    add_callout(doc, "Primary risk", "The model can appear attractive while demand remains entirely assumed. Paid conversion—not document completeness—is the governing proof.")
    add_pull_quote(doc, "A blueprint is finished only when it specifies what reality must prove next.")
    add_action_box(doc, [["Hold Day-60 decision review", "Founder + adviser", "Day 60", "Signed decision record"], ["Archive assumptions that evidence disproves", "Founder", "At review", "Updated register and revised model"]])

    # Back matter
    doc.add_page_break()
    doc.add_paragraph("Assumption & Evidence Register", style="Heading 1")
    add_table(doc, ["ID", "Type", "Statement", "Confidence", "Owner", "Review"], [
        ["A-01", "Assumption", "Buyers pay £3,500", "Low", "Founder", "Day 60"],
        ["A-02", "Estimate", "Direct cost £650/sprint", "Medium", "Founder", "After each sprint"],
        ["A-03", "Assumption", "Capacity three sprints/month", "Medium", "Founder", "After three deliveries"],
        ["A-04", "Assumption", "Same-month collection", "Low", "Founder", "Weekly"],
        ["A-05", "Assumption", "Opening cash £25,000", "High", "Founder", "Before launch"],
    ])
    doc.add_paragraph("Evidence note", style="Heading 2")
    doc.add_paragraph("This demonstration intentionally contains no external market claims. All market, price, demand, conversion, delivery-cost and collection inputs are assumptions or estimates. In a real blueprint, current external claims would require inspectable sources with publication/access date, geography and limitations.")
    doc.add_paragraph("Colophon", style="Heading 2")
    doc.add_paragraph("Version 0.1 · Prepared 21 August 2026 · Fictional example generated to demonstrate the Master Execution Blueprint skill. Financial calculations are reproduced in fieldnote-financial-model.xlsx. Word fields may require an update on opening.")
    doc.save(DOCX_PATH)


def verify_outputs() -> dict:
    wb = load_workbook(XLSX_PATH, data_only=False)
    assert wb.sheetnames == ["Summary", "Assumptions", "Downside", "Base", "Upside"]
    assert wb["Base"]["D2"].value == "=B2*C2"
    assert wb["Base"]["R13"].value == "=Q13+P13"
    assert wb["Summary"]["I3"].value == "='Base'!R14"
    doc = Document(DOCX_PATH)
    headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
    required = [
        "Executive Decision Summary", "Purpose & Strategic Thesis", "Market Evidence & Offer",
        "Go-to-Market System", "Operating Model & Governance", "Financial Model & Cash",
        "Roadmap, Risks & Decision Triggers", "Assumption & Evidence Register",
    ]
    for title in required:
        assert title in headings, title
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            full_text += "\n" + " | ".join(cell.text for cell in row.cells)
    for phrase in ["Fictional demonstration", "£3,500", "Day 60", "Pass condition", "Founder compensation"]:
        assert phrase.lower() in full_text.lower(), phrase
    payload = {
        "ok": True,
        "generated": [XLSX_PATH.name, DOCX_PATH.name],
        "financial_results": {k: {x: v for x, v in r.items() if x != "months"} for k, r in RESULTS.items()},
        "workbook_sheets": wb.sheetnames,
        "heading_count": len(headings),
        "table_count": len(doc.tables),
        "paragraph_count": len(doc.paragraphs),
    }
    VERIFY_PATH.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    return payload


if __name__ == "__main__":
    build_workbook()
    build_document()
    print(json.dumps(verify_outputs(), indent=2))
