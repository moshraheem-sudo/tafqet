# -*- coding: utf-8 -*-
"""
ReportLab PDF exporter with full Arabic RTL reshaping and bidirectional text support.
Uses Windows system fonts (Arial / Tahoma) or fallback fonts for pristine Arabic rendering.
"""

import os
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    HAS_ARABIC_SUPPORT = True
except ImportError:
    HAS_ARABIC_SUPPORT = False

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


def shape_arabic(text: str) -> str:
    """Reshape Arabic letters and apply BiDi algorithm for PDF rendering."""
    if not text:
        return ""
    if HAS_ARABIC_SUPPORT:
        try:
            reshaped = arabic_reshaper.reshape(str(text))
            return get_display(reshaped)
        except Exception:
            return str(text)
    return str(text)


def register_arabic_fonts() -> str:
    """Finds and registers a suitable TrueType font for Arabic rendering."""
    registered_font_name = "ArabicFont"
    candidates = [
        Path(os.environ.get("WINDIR", "C:\\Windows")) / "Fonts" / "arial.ttf",
        Path(os.environ.get("WINDIR", "C:\\Windows")) / "Fonts" / "tahoma.ttf",
        Path(os.environ.get("WINDIR", "C:\\Windows")) / "Fonts" / "segoeui.ttf",
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/tahoma.ttf"),
    ]
    for font_path in candidates:
        if font_path.exists():
            try:
                pdfmetrics.registerFont(TTFont(registered_font_name, str(font_path)))
                bold_path = font_path.parent / (font_path.stem + "bd.ttf")
                if bold_path.exists():
                    pdfmetrics.registerFont(TTFont(f"{registered_font_name}-Bold", str(bold_path)))
                return registered_font_name
            except Exception:
                continue
    return "Helvetica"


class PDFExporter:
    """Exports financial reports, receipts, and summaries to PDF with RTL Arabic."""

    def __init__(self):
        self.font_name = register_arabic_fonts()

    def export_report(
        self,
        output_path: str or Path,
        title: str,
        subtitle: str,
        records: List[Dict[str, Any]],
        template_type: str = "statement",  # 'statement', 'receipt', 'contract'
        company_name: str = "TafqeetPro Financial Report",
    ) -> bool:
        doc = SimpleDocTemplate(
            str(output_path),
            pagesize=A4,
            rightMargin=36,
            leftMargin=36,
            topMargin=40,
            bottomMargin=40,
        )

        story = []
        styles = getSampleStyleSheet()

        title_style = ParagraphStyle(
            "ArabicTitle",
            parent=styles["Heading1"],
            fontName=self.font_name,
            fontSize=18,
            leading=24,
            alignment=1,  # Center
            textColor=colors.HexColor("#1e293b"),
        )

        subtitle_style = ParagraphStyle(
            "ArabicSubtitle",
            parent=styles["Normal"],
            fontName=self.font_name,
            fontSize=11,
            leading=16,
            alignment=1,  # Center
            textColor=colors.HexColor("#64748b"),
        )

        cell_style = ParagraphStyle(
            "ArabicCell",
            parent=styles["Normal"],
            fontName=self.font_name,
            fontSize=9,
            leading=13,
            alignment=2,  # Right aligned
            textColor=colors.HexColor("#1e293b"),
        )

        cell_header_style = ParagraphStyle(
            "ArabicHeaderCell",
            parent=styles["Normal"],
            fontName=self.font_name,
            fontSize=10,
            leading=14,
            alignment=1,  # Center
            textColor=colors.white,
        )

        # Header
        story.append(Paragraph(shape_arabic(title), title_style))
        story.append(Spacer(1, 6))
        story.append(Paragraph(shape_arabic(subtitle), subtitle_style))
        story.append(Spacer(1, 16))

        # Table data
        headers = [
            shape_arabic("ملاحظات / تاريخ"),
            shape_arabic("المبلغ كتابة (فقط لا غير)"),
            shape_arabic("العملة"),
            shape_arabic("المبلغ رقماً"),
            shape_arabic("ت"),
        ]

        table_data = [[Paragraph(h, cell_header_style) for h in headers]]

        for idx, rec in enumerate(records, start=1):
            amount_val = str(rec.get("formatted_amount") or rec.get("raw_amount", ""))
            curr = str(rec.get("currency_code", ""))
            tafqeet_text = str(rec.get("result_text", ""))
            note = str(rec.get("notes") or rec.get("created_at", ""))

            row = [
                Paragraph(shape_arabic(note), cell_style),
                Paragraph(shape_arabic(tafqeet_text), cell_style),
                Paragraph(shape_arabic(curr), cell_style),
                Paragraph(shape_arabic(amount_val), cell_style),
                Paragraph(str(idx), cell_style),
            ]
            table_data.append(row)

        col_widths = [100, 250, 50, 90, 30]
        table = Table(table_data, colWidths=col_widths, repeatRows=1)
        table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#3b82f6")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#cbd5e1")),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.HexColor("#ffffff"), colors.HexColor("#f8fafc")]),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )
        story.append(table)
        story.append(Spacer(1, 20))

        # Footer info
        footer_text = f"تم استخراج هذا المستند بواسطة TafqeetPro — {company_name}"
        footer_style = ParagraphStyle(
            "ArabicFooter",
            parent=styles["Normal"],
            fontName=self.font_name,
            fontSize=8,
            leading=12,
            alignment=1,
            textColor=colors.HexColor("#94a3b8"),
        )
        story.append(Paragraph(shape_arabic(footer_text), footer_style))

        doc.build(story)
        return True
