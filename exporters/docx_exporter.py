# -*- coding: utf-8 -*-
"""
Word (DOCX) document exporter with RTL tables and official templates:
- Financial Statements (كشف مالي / كشوف حسابات)
- Receipts (سندات قبض وصرف)
- Contracts / Extracts (عقود ومستخلصات مالية)
"""

from pathlib import Path
from typing import Any, Dict, List

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


def set_cell_rtl(cell):
    """Sets Right-to-Left text direction on a Word table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    # Check if tcMar or bidi exists
    bidi = OxmlElement("w:bidi")
    tcPr.append(bidi)


def set_paragraph_rtl(p):
    """Sets paragraph to Right-to-Left (RTL)."""
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pPr = p._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    pPr.append(bidi)


class DocxExporter:
    """Exports structured Word documents with Arabic RTL support."""

    @staticmethod
    def export_report(
        output_path: str or Path,
        title: str,
        subtitle: str,
        records: List[Dict[str, Any]],
        template_type: str = "statement",  # 'statement', 'receipt', 'contract'
    ) -> bool:
        doc = docx.Document()

        # Page setup
        for section in doc.sections:
            section.top_margin = Inches(0.8)
            section.bottom_margin = Inches(0.8)
            section.left_margin = Inches(0.8)
            section.right_margin = Inches(0.8)

        # Title
        p_title = doc.add_paragraph()
        set_paragraph_rtl(p_title)
        run_title = p_title.add_run(title)
        run_title.font.name = "Arial"
        run_title.font.size = Pt(18)
        run_title.font.bold = True
        run_title.font.color.rgb = RGBColor(30, 41, 59)

        # Subtitle
        p_sub = doc.add_paragraph()
        set_paragraph_rtl(p_sub)
        run_sub = p_sub.add_run(subtitle)
        run_sub.font.name = "Arial"
        run_sub.font.size = Pt(11)
        run_sub.font.color.rgb = RGBColor(100, 116, 139)

        doc.add_paragraph()  # Spacer

        # Template Header Details
        if template_type == "contract":
            p_desc = doc.add_paragraph()
            set_paragraph_rtl(p_desc)
            r_desc = p_desc.add_run("ملحق مالي رسمي خاص بالمطابقات والعقود والمستخلصات المعتمدة:")
            r_desc.font.name = "Arial"
            r_desc.font.size = Pt(12)
            r_desc.font.bold = True
        elif template_type == "receipt":
            p_desc = doc.add_paragraph()
            set_paragraph_rtl(p_desc)
            r_desc = p_desc.add_run("سند توثيق المبالغ المالية المصروفة أو المقبوضة:")
            r_desc.font.name = "Arial"
            r_desc.font.size = Pt(12)
            r_desc.font.bold = True

        # Table
        table = doc.add_table(rows=1, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"

        # Table RTL property
        tblPr = table._tbl.tblPr
        bidiVisual = OxmlElement("w:bidiVisual")
        tblPr.append(bidiVisual)

        headers = ["ت", "المبلغ رقماً", "العملة", "المبلغ كتابة (فقط لا غير)", "ملاحظات"]
        hdr_cells = table.rows[0].cells
        for i, header_text in enumerate(headers):
            cell = hdr_cells[i]
            set_cell_rtl(cell)
            p = cell.paragraphs[0]
            set_paragraph_rtl(p)
            run = p.add_run(header_text)
            run.font.name = "Arial"
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(255, 255, 255)
            # Background shading
            tcPr = cell._tc.get_or_add_tcPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), "2563EB")
            tcPr.append(shd)

        for idx, rec in enumerate(records, start=1):
            row_cells = table.add_row().cells
            amount_val = str(rec.get("formatted_amount") or rec.get("raw_amount", ""))
            curr = str(rec.get("currency_code", ""))
            tafqeet_text = str(rec.get("result_text", ""))
            notes = str(rec.get("notes") or rec.get("created_at", ""))

            vals = [str(idx), amount_val, curr, tafqeet_text, notes]
            for c_idx, val in enumerate(vals):
                cell = row_cells[c_idx]
                set_cell_rtl(cell)
                p = cell.paragraphs[0]
                set_paragraph_rtl(p)
                r = p.add_run(val)
                r.font.name = "Arial"
                r.font.size = Pt(9.5)

        doc.add_paragraph()  # Spacer

        # Signatures section for contracts/receipts
        if template_type in ("contract", "receipt"):
            sig_table = doc.add_table(rows=2, cols=3)
            sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
            sig_tblPr = sig_table._tbl.tblPr
            sig_tblPr.append(OxmlElement("w:bidiVisual"))

            sig_headers = ["إعداد المحاسب", "تدقيق الحسابات", "اعتماد الإدارة المالية"]
            for col_idx, text in enumerate(sig_headers):
                cell = sig_table.rows[0].cells[col_idx]
                set_cell_rtl(cell)
                p = cell.paragraphs[0]
                set_paragraph_rtl(p)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(text)
                r.font.name = "Arial"
                r.font.bold = True

            for col_idx in range(3):
                cell = sig_table.rows[1].cells[col_idx]
                set_cell_rtl(cell)
                p = cell.paragraphs[0]
                set_paragraph_rtl(p)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run("\n........................\nالتوقيع والختم")
                r.font.name = "Arial"
                r.font.size = Pt(9)
                r.font.color.rgb = RGBColor(120, 120, 120)

        # Footer
        p_ft = doc.add_paragraph()
        set_paragraph_rtl(p_ft)
        p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_ft = p_ft.add_run("\nتم إنشاء هذا المستند بواسطة نظام التفقيط الذكي TafqeetPro")
        r_ft.font.name = "Arial"
        r_ft.font.size = Pt(8.5)
        r_ft.font.color.rgb = RGBColor(150, 150, 150)

        doc.save(str(output_path))
        return True
