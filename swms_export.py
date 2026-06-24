# swms_export.py
# SWMS Builder — document export (DOCX + printable HTML). No Streamlit dependency.
#
# Produces a Safe Work Method Statement that mirrors the company template layout:
# a repeating title block, Section 1..6 with the same headings and tables.

import io
import html as _html
from typing import Callable, Optional

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

HEADER_BLUE = RGBColor(0x1F, 0x4E, 0x79)
GREY = RGBColor(0x6B, 0x72, 0x80)


# ---------------------------------------------------------------------------
# Low-level DOCX helpers
# ---------------------------------------------------------------------------
def _shade_cell(cell, hex_color):
    """Apply a background fill to a table cell."""
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def _set_repeat_header(row):
    """Mark a table row to repeat as a header on each page."""
    tr_pr = row._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    tr_pr.append(th)


def _cell_text(cell, text, bold=False, size=9, color=None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    if align is not None:
        p.alignment = align
    run = p.add_run("" if text is None else str(text))
    run.bold = bold
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    return p


def _heading(doc, text, size=12):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = HEADER_BLUE
    p.space_after = Pt(2)
    return p


def _kv_table(doc, pairs, label_width=2.4):
    """Two-column key/value table (used by Section 1 & Activity Details)."""
    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, v in pairs:
        row = table.add_row().cells
        _cell_text(row[0], k, bold=True, size=9)
        _shade_cell(row[0], "F2F4F7")
        _cell_text(row[1], v, size=9)
        row[0].width = Inches(label_width)
        row[1].width = Inches(4.0)
    doc.add_paragraph()
    return table


def _title_block(doc, meta):
    """The repeating SWMS header table at the top of the document."""
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = table.rows[0].cells
    _cell_text(c[0], "SAFE WORK METHOD STATEMENT\nfor HSE Critical Activities",
               bold=True, size=11, color=HEADER_BLUE, align=WD_ALIGN_PARAGRAPH.CENTER)
    _cell_text(c[1], "SHE DOCUMENT", bold=True, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
    rev = meta.get("revision", "A")
    rev_date = meta.get("rev_date", "")
    doc_no = meta.get("doc_no", "")
    _cell_text(c[2], f"Revision {rev} – {rev_date}\nDoc. No. {doc_no}",
               size=8, align=WD_ALIGN_PARAGRAPH.CENTER)
    for cell in c:
        _shade_cell(cell, "EAF1FB")
    doc.add_paragraph()


def _checklist_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        _cell_text(hdr[i], h, bold=True, size=9, color=RGBColor(0xFF, 0xFF, 0xFF))
        _shade_cell(hdr[i], "1F4E79")
    _set_repeat_header(table.rows[0])
    for r in rows:
        cells = table.add_row().cells
        for i, val in enumerate(r):
            _cell_text(cells[i], val, size=9)
            if widths and i < len(widths):
                cells[i].width = Inches(widths[i])
    doc.add_paragraph()
    return table


def _yn(value):
    return "Yes" if value else "No"


# ---------------------------------------------------------------------------
# Main DOCX builder
# ---------------------------------------------------------------------------
def build_docx(doc_data: dict,
               image_resolver: Optional[Callable[[str], Optional[bytes]]] = None) -> bytes:
    """
    Build a SWMS .docx from a document dict and return the file bytes.

    image_resolver(filename) -> raw image bytes (or None). Used to embed
    Section 2 drawings/photos; if omitted, captions are listed instead.
    """
    meta = doc_data.get("meta", {})
    g = doc_data.get("general", {})
    act = doc_data.get("activity", {})

    document = Document()
    for section in document.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.7)
        section.right_margin = Inches(0.7)

    base = document.styles["Normal"]
    base.font.name = "Calibri"
    base.font.size = Pt(10)

    _title_block(document, meta)

    intro = document.add_paragraph()
    r = intro.add_run(
        "This form serves as a critical tool for HSE pre-planning and risk "
        "management. It is mandatory that the task initiator completes it prior to "
        "commencing any safety-critical activity, to ensure all associated hazards "
        "are identified and properly controlled."
    )
    r.italic = True
    r.font.size = Pt(8.5)
    r.font.color.rgb = GREY

    # ---- Section 1: General Details ----
    _heading(document, "Section 1: General Details")
    _kv_table(document, [
        ("Activity Title / Scope", g.get("activity_title", "")),
        ("Specific Location", g.get("specific_location", "")),
        ("Date of Activity", g.get("date_of_activity", "")),
        ("Activity Expected Duration", g.get("duration", "")),
        ("Method Statement #", g.get("method_statement_no", "")),
        ("Responsible FOD Department & Section", g.get("responsible_dept", "")),
        ("Business Line Focal Point",
         f"{g.get('bl_focal_name','')}  |  {g.get('bl_focal_email','')}  |  {g.get('bl_focal_phone','')}"),
        ("Contractor Focal Point",
         f"{g.get('contractor_focal_name','')}  |  {g.get('contractor_focal_email','')}  |  {g.get('contractor_focal_phone','')}"),
        ("Prepared by", g.get("prepared_by", "")),
        ("Short Summary for the task / activity", g.get("short_summary", "")),
        ("Location on GIS Map", g.get("gis_location", "")),
    ])

    # ---- Section 2: Drawings & Photos ----
    _heading(document, "Section 2: Picture, Design or Drawing")
    images = doc_data.get("drawings", {}).get("images", [])
    if not images:
        p = document.add_paragraph("N/A")
        p.runs[0].font.size = Pt(9)
    else:
        for img in images:
            data = image_resolver(img.get("filename")) if image_resolver else None
            if data:
                try:
                    document.add_picture(io.BytesIO(data), width=Inches(5.5))
                    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                except Exception:
                    pass
            cap = document.add_paragraph()
            cr = cap.add_run(img.get("caption", "") or img.get("filename", ""))
            cr.italic = True
            cr.font.size = Pt(8.5)
            cr.font.color.rgb = GREY
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    document.add_paragraph()

    # ---- Section 3: Activity Details ----
    _heading(document, "Section 2: Activity Details")
    quals = act.get("qualifications", [])
    _kv_table(document, [
        ("# of Engaged Staff", act.get("num_staff", "")),
        ("Staff Qualifications", "\n".join(f"• {q}" for q in quals)),
        ("PPE Planned for the activity",
         (act.get("ppe_note", "") + ("\n" if act.get("ppe") else "")
          + "\n".join(f"• {p}" for p in act.get("ppe", [])))),
        ("Summary of the Isolation Planned",
         "\n".join(f"• {i}" for i in act.get("isolation_points", []))),
    ])

    # ---- Section 3: Work step by step ----
    _heading(document, "Section 3: Work step by step")
    steps = doc_data.get("steps", [])
    if not steps:
        document.add_paragraph("No work steps defined.").runs[0].font.size = Pt(9)
    else:
        st_table = document.add_table(rows=1, cols=3)
        st_table.style = "Table Grid"
        hdr = st_table.rows[0].cells
        for i, h in enumerate(["#", "Work Step", "Responsible"]):
            _cell_text(hdr[i], h, bold=True, size=9, color=RGBColor(0xFF, 0xFF, 0xFF))
            _shade_cell(hdr[i], "1F4E79")
        _set_repeat_header(st_table.rows[0])
        for idx, step in enumerate(steps, start=1):
            cells = st_table.add_row().cells
            _cell_text(cells[0], idx, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)
            _cell_text(cells[1], step.get("text", ""), size=9)
            _cell_text(cells[2], step.get("discipline", ""), size=9)
            cells[0].width = Inches(0.4)
            cells[1].width = Inches(5.4)
            cells[2].width = Inches(1.6)
        document.add_paragraph()

    # ---- Section 4: Hazards & Controls ----
    _heading(document, "Section 4: Key Potential Hazards and their Key Controls")
    hazards = doc_data.get("hazards", [])
    _checklist_table(
        document,
        ["Potential Hazard", "Key Controls"],
        [[h.get("hazard", ""), h.get("controls", "")] for h in hazards]
        or [["", ""]],
        widths=[3.0, 4.4],
    )

    # ---- Section 4: Documentation & Certificates ----
    _heading(document, "Documentation and Certificates")
    docs = doc_data.get("documents", [])
    _checklist_table(
        document,
        ["#", "Key Item", "Criteria", "Required", "Submitted", "HSE Comments"],
        [[str(i + 1), d.get("item", ""), d.get("criteria", ""),
          _yn(d.get("required")), _yn(d.get("submitted")), d.get("comments", "")]
         for i, d in enumerate(docs)] or [["", "", "", "", "", ""]],
        widths=[0.3, 2.4, 2.2, 0.7, 0.7, 1.5],
    )

    # ---- Section 5: Key Support Required from SHE ----
    _heading(document, "Section 5: Key Support Required from SHE")
    support = doc_data.get("support", [])
    _checklist_table(
        document,
        ["#", "Key Support Required from SHE", "Criteria", "Required", "HSE Comments"],
        [[str(i + 1), s.get("item", ""), s.get("criteria", ""),
          _yn(s.get("required")), s.get("comments", "")]
         for i, s in enumerate(support)] or [["", "", "", "", ""]],
        widths=[0.3, 2.6, 2.4, 0.8, 1.5],
    )

    # ---- Section 6: Endorsements / Approvals ----
    _heading(document, "Section 6: Endorsements / Approvals")
    ap = doc_data.get("approvals", {})
    _checklist_table(
        document,
        ["Role", "Name / Function", "Signature", "Date"],
        [["Prepared by", ap.get("prepared_by", ""), "", ""],
         ["Reviewed by (HSE Team)", ap.get("reviewed_by", ""), "", ""],
         ["Approved by (Business Line)", ap.get("approved_by", ""), "", ""]],
        widths=[2.0, 3.0, 1.5, 1.0],
    )

    # ---- Expert sign-off appendix ----
    signoffs = doc_data.get("signoffs", {})
    if signoffs:
        _heading(document, "Multi-disciplinary Expert Review", size=11)
        _checklist_table(
            document,
            ["Discipline", "Status", "Reviewer", "Date", "Notes"],
            [[disc, s.get("status", ""), s.get("by", ""), s.get("at", ""), s.get("note", "")]
             for disc, s in signoffs.items()],
            widths=[1.6, 1.2, 1.6, 1.2, 1.8],
        )

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Printable HTML preview (used in-app)
# ---------------------------------------------------------------------------
def build_html(doc_data: dict) -> str:
    meta = doc_data.get("meta", {})
    g = doc_data.get("general", {})
    act = doc_data.get("activity", {})
    e = _html.escape

    def kv(rows):
        body = "".join(
            f"<tr><th style='text-align:left;background:#F2F4F7;padding:6px;"
            f"border:1px solid #d0d7de;width:32%'>{e(k)}</th>"
            f"<td style='padding:6px;border:1px solid #d0d7de;white-space:pre-line'>{e(str(v))}</td></tr>"
            for k, v in rows
        )
        return f"<table style='border-collapse:collapse;width:100%'>{body}</table>"

    def grid(headers, rows):
        th = "".join(
            f"<th style='background:#1F4E79;color:#fff;padding:6px;border:1px solid #d0d7de'>{e(h)}</th>"
            for h in headers
        )
        trs = "".join(
            "<tr>" + "".join(
                f"<td style='padding:6px;border:1px solid #d0d7de;vertical-align:top'>{e(str(c))}</td>"
                for c in r) + "</tr>"
            for r in rows
        )
        return (f"<table style='border-collapse:collapse;width:100%'>"
                f"<thead><tr>{th}</tr></thead><tbody>{trs}</tbody></table>")

    def h(text):
        return f"<h3 style='color:#1F4E79;margin:18px 0 6px'>{e(text)}</h3>"

    parts = []
    parts.append(
        "<div style='border:1px solid #d0d7de;border-radius:8px;padding:12px;"
        "background:#EAF1FB;display:flex;justify-content:space-between;align-items:center'>"
        "<b style='color:#1F4E79;font-size:16px'>SAFE WORK METHOD STATEMENT — for HSE Critical Activities</b>"
        f"<span style='color:#6b7280;font-size:12px'>Rev {e(meta.get('revision','A'))} – "
        f"{e(meta.get('rev_date',''))} · {e(meta.get('doc_no',''))}</span></div>"
    )

    parts.append(h("Section 1: General Details"))
    parts.append(kv([
        ("Activity Title / Scope", g.get("activity_title", "")),
        ("Specific Location", g.get("specific_location", "")),
        ("Date of Activity", g.get("date_of_activity", "")),
        ("Activity Expected Duration", g.get("duration", "")),
        ("Method Statement #", g.get("method_statement_no", "")),
        ("Responsible FOD Department & Section", g.get("responsible_dept", "")),
        ("Business Line Focal Point",
         f"{g.get('bl_focal_name','')} | {g.get('bl_focal_email','')} | {g.get('bl_focal_phone','')}"),
        ("Contractor Focal Point",
         f"{g.get('contractor_focal_name','')} | {g.get('contractor_focal_email','')} | {g.get('contractor_focal_phone','')}"),
        ("Prepared by", g.get("prepared_by", "")),
        ("Short Summary", g.get("short_summary", "")),
        ("Location on GIS Map", g.get("gis_location", "")),
    ]))

    parts.append(h("Section 2: Activity Details"))
    parts.append(kv([
        ("# of Engaged Staff", act.get("num_staff", "")),
        ("Staff Qualifications", "\n".join(f"• {q}" for q in act.get("qualifications", []))),
        ("PPE Planned",
         act.get("ppe_note", "") + "\n" + "\n".join(f"• {p}" for p in act.get("ppe", []))),
        ("Summary of Isolation Planned",
         "\n".join(f"• {i}" for i in act.get("isolation_points", []))),
    ]))

    parts.append(h("Section 3: Work step by step"))
    parts.append(grid(["#", "Work Step", "Responsible"],
                      [[i + 1, s.get("text", ""), s.get("discipline", "")]
                       for i, s in enumerate(doc_data.get("steps", []))]))

    parts.append(h("Section 4: Key Potential Hazards and their Key Controls"))
    parts.append(grid(["Potential Hazard", "Key Controls"],
                      [[hz.get("hazard", ""), hz.get("controls", "")]
                       for hz in doc_data.get("hazards", [])]))

    parts.append(h("Documentation and Certificates"))
    parts.append(grid(["#", "Key Item", "Criteria", "Required", "Submitted", "HSE Comments"],
                      [[i + 1, d.get("item", ""), d.get("criteria", ""),
                        _yn(d.get("required")), _yn(d.get("submitted")), d.get("comments", "")]
                       for i, d in enumerate(doc_data.get("documents", []))]))

    parts.append(h("Section 5: Key Support Required from SHE"))
    parts.append(grid(["#", "Key Support Required from SHE", "Criteria", "Required", "HSE Comments"],
                      [[i + 1, s.get("item", ""), s.get("criteria", ""),
                        _yn(s.get("required")), s.get("comments", "")]
                       for i, s in enumerate(doc_data.get("support", []))]))

    parts.append(h("Section 6: Endorsements / Approvals"))
    ap = doc_data.get("approvals", {})
    parts.append(grid(["Role", "Name / Function"],
                      [["Prepared by", ap.get("prepared_by", "")],
                       ["Reviewed by (HSE Team)", ap.get("reviewed_by", "")],
                       ["Approved by (Business Line)", ap.get("approved_by", "")]]))

    return "<div style='font-family:Calibri,Arial,sans-serif;font-size:13px'>" + "".join(parts) + "</div>"
