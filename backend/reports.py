"""Excel and PDF report builders. Each takes plain rows and returns bytes."""
import io
from datetime import datetime
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet

NAVY = "21385E"
TEAL = "0E7C7B"
IST = ZoneInfo("Asia/Kolkata")


def _stamp() -> str:
    return datetime.now(IST).strftime("%d %b %Y, %I:%M %p IST")


def make_excel(title: str, headers: list, rows: list) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = title[:31]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(headers), 1))
    c = ws.cell(row=1, column=1, value=f"Tarcin Lab Kit Manager — {title}")
    c.font = Font(size=14, bold=True, color=NAVY)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(headers), 1))
    ws.cell(row=2, column=1, value=f"Generated {_stamp()}").font = Font(size=9, italic=True, color="666666")
    header_fill = PatternFill("solid", fgColor=NAVY)
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r, row in enumerate(rows, start=4):
        for col, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=col, value=value)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        if r % 2 == 0:
            for col in range(1, len(headers) + 1):
                ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor="EEF4F7")
    for col, h in enumerate(headers, start=1):
        width = max(len(str(h)) + 2, 12)
        for row in rows:
            if col - 1 < len(row):
                width = min(max(width, len(str(row[col - 1])) + 2), 42)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{3 + len(rows)}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def make_pdf(title: str, subtitle: str, headers: list, rows: list, landscape_mode=True) -> bytes:
    buf = io.BytesIO()
    page = landscape(A4) if landscape_mode else A4
    doc = SimpleDocTemplate(buf, pagesize=page, leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=14 * mm, bottomMargin=14 * mm,
                            title=f"Tarcin Lab Kit Manager — {title}")
    styles = getSampleStyleSheet()
    story = [
        Paragraph(f"Tarcin Lab Kit Manager — {title}", styles["Title"]),
        Paragraph(subtitle or f"Generated {_stamp()}", styles["Normal"]),
        Spacer(1, 6 * mm),
    ]
    # Header/body cells are Paragraphs, so their text colour comes from the
    # paragraph style — TableStyle TEXTCOLOR does not affect Paragraph text.
    # Use dedicated styles so header text is cream/white on the navy row.
    cell_style = ParagraphStyle(
        "ReportCell", parent=styles["Normal"], fontSize=8.5, leading=11,
        textColor=colors.HexColor("#16263F"))
    header_style = ParagraphStyle(
        "ReportHeader", parent=styles["Normal"], fontSize=8.5, leading=11,
        textColor=colors.HexColor("#FFF8EC"))
    data = [[Paragraph(f"<b>{h}</b>", header_style) for h in headers]]
    for row in rows:
        data.append([Paragraph(str(v).replace("\n", "<br/>"), cell_style) for v in row])
    if not rows:
        data.append([Paragraph("No records.", cell_style)] + [Paragraph("", cell_style)] * (len(headers) - 1))
    table = Table(data, repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + NAVY)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B9CBD6")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF4F7")]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(table)
    story.append(Spacer(1, 6 * mm))
    story.append(Paragraph(f"Generated {_stamp()} · Tarcin Lab Kit Manager", styles["Normal"]))
    doc.build(story)
    return buf.getvalue()


def make_kit_labels_pdf(kits: list) -> bytes:
    """Printable QR labels. kits: list of (kit_code, name, qr_png_bytes)."""
    from reportlab.platypus import Image as RLImage

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=12 * mm, rightMargin=12 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm,
                            title="Tarcin Lab Kit Manager — Kit QR Labels")
    styles = getSampleStyleSheet()
    cells = []
    for code, name, png in kits:
        img = RLImage(io.BytesIO(png), width=34 * mm, height=34 * mm)
        label = [img,
                 Paragraph(f"<b>{code}</b>", styles["Normal"]),
                 Paragraph(name, styles["Normal"]),
                 Paragraph("Scan to issue / return", styles["Normal"])]
        cells.append(label)
    # 3 labels per row
    rows = [cells[i:i + 3] for i in range(0, len(cells), 3)]
    for row in rows:
        while len(row) < 3:
            row.append(Paragraph("", styles["Normal"]))
    table = Table(rows, colWidths=[58 * mm] * 3)
    table.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9CBD6")),
        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#B9CBD6")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story = [Paragraph("Tarcin Lab Kit Manager — Kit QR Labels", styles["Title"]),
             Spacer(1, 4 * mm), table]
    doc.build(story)
    return buf.getvalue()


def make_issue_receipt_pdf(*, item, issued_to, phone, college, team, purpose,
                           issued_at, due_at, issued_by, returned_at="",
                           qr_png_bytes=None) -> bytes:
    """Printable issue receipt: item, issued to, due date, kit QR."""
    from reportlab.platypus import Image as RLImage
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=16 * mm, rightMargin=16 * mm,
                            topMargin=16 * mm, bottomMargin=16 * mm,
                            title="Tarcin Lab Kit Manager — Issue Receipt")
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("ReceiptTitle", parent=styles["Title"],
                                 textColor=colors.HexColor("#" + NAVY), fontSize=20)
    label_style = ParagraphStyle("ReceiptLabel", parent=styles["Normal"],
                                 textColor=colors.HexColor("#52677F"), fontSize=9,
                                 leading=12)
    value_style = ParagraphStyle("ReceiptValue", parent=styles["Normal"],
                                 textColor=colors.HexColor("#16263F"), fontSize=11,
                                 leading=14)
    rows_data = [
        ("Item", item), ("Issued to", issued_to), ("Phone", phone or "—"),
        ("College / organisation", college or "—"), ("Team", team or "—"),
        ("Purpose", purpose or "—"), ("Issued at", issued_at),
        ("Return due", due_at), ("Issued by", issued_by or "—"),
    ]
    if returned_at:
        rows_data.append(("Returned at", returned_at))
    table = Table([[Paragraph(k.upper(), label_style),
                    Paragraph(f"<b>{v}</b>", value_style)] for k, v in rows_data],
                  colWidths=[52 * mm, 118 * mm])
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B9CBD6")),
        ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#EEF4F7")]),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
    ]))
    story = [Paragraph("Tarcin Lab Kit Manager", title_style),
             Paragraph("Issue receipt — please return the item by the due date.",
                       styles["Normal"]), Spacer(1, 6 * mm), table]
    if qr_png_bytes:
        story += [Spacer(1, 8 * mm),
                  RLImage(io.BytesIO(qr_png_bytes), width=36 * mm, height=36 * mm),
                  Paragraph("Scan this QR on the kit label to open issue / return.",
                            label_style)]
    story += [Spacer(1, 8 * mm),
              Paragraph(f"Generated {_stamp()} · Tarcin Lab Kit Manager", label_style)]
    doc.build(story)
    return buf.getvalue()
