# import sys
# print(sys.executable)

# ===== This file creates the final formatted PDF invoice
# ===== which includes the invoice info from SHEETS and the uploaded logo,
# ===== SimpleDocTemplate, Paragraph, Image, and Spacer from reportlab.platypus
# ===== getSampleStyleSheet from reportlab.lib.styles
# ===== and page size as letter from reportlab.lib.pagesizes, etc.

# ===== BEGIN - Imports =====
from decimal import Decimal
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT, TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Table,
    TableStyle,
    Image,
    Spacer,
)
from openpyxl import load_workbook
from pathlib import Path
# Business and client details live in my_details.py (not on GitHub)
from my_details import (
    logo_file,
    business_name,
    business_tag,
    business_location,
    business_phone,
    website,
    business_email,
    zelle_email,
    client_name,
    payable_to,
    payment_method,
    payment_terms,
    invoice_folder,
)
# ===== END - Imports

# Load the data file
workbook = load_workbook("invoice_data.xlsx", data_only=True)
sheet = workbook["SLP Invoice"]
# empty cells as 0
def read_number(cell):
    return Decimal(str(sheet[cell].value or 0))
# cleanup text
def read_text(cell):
    text = str(sheet[cell].value or "").strip()
    return text.replace("&", "&amp;").replace("\n", "<br/>")

# ===== BEGIN - Constants ====
# Brand colors
BRAND_BLUE = colors.HexColor("#101C29")  # navy
BRAND_TEAL = colors.HexColor("#087F90")  # new: accent
LIGHT_GRAY = colors.HexColor("#EEF8F9")  # pale teal shading
GRID_GRAY = colors.HexColor("#DCE6EF")   # table lines

# Layout
TOTAL_ROWS = 12  # data rows to show, filled or blank

# Billing rates (read from the sheet)
HOURLY_RATE = read_number("B34")
MILEAGE_RATE = read_number("F34")
PER_DIEM_RATE = read_number("H34")
PRIORITY_SERVICE_FEE = read_number("C34")
# ===== END Constants =====

# Get the date and invoice number
invoice_date = sheet["I38"].value.strftime("%m/%d/%Y")
invoice_number = read_text("I39")

# ===== BEGIN - Invoice details =====

# ===== Inputs from the Sheet =====
# Invoice input
billable_miles = read_number("G24")
per_diem_days = read_number("F64")
priority_service_count = read_number("F66")
supplies_total = read_number("I65")
adjustments_total = read_number("I67")
supplies_note = read_text("G65") if supplies_total else ""
adjustments_note = read_text("G67") if adjustments_total else ""
total_hours = read_number("G22")
# ===== END - Invoice details =====

# ===== Calculations =====
mileage_total = billable_miles * MILEAGE_RATE
per_diem_total = per_diem_days * PER_DIEM_RATE
priority_service_total = priority_service_count * PRIORITY_SERVICE_FEE
mileage_note = f"{billable_miles} miles @ ${MILEAGE_RATE} per mile"
per_diem_note = f"{per_diem_days} days @ ${PER_DIEM_RATE:.2f} per day"
priority_service_note = f"{priority_service_count} @ ${PRIORITY_SERVICE_FEE:.2f}"

# ===== BEGIN - Format invoice elements =====
doc = SimpleDocTemplate(
    str(Path(invoice_folder) / f"{business_name} Invoice {invoice_number}.pdf"),
    pagesize=letter,
    leftMargin=0.75*inch,
    rightMargin=0.75*inch,
    topMargin=0.15*inch,
    bottomMargin=0.7*inch,
)

# ===== BEGIN - Styles =====
styles = getSampleStyleSheet()
style_regular = ParagraphStyle(
    name="InvoiceBlue",
    parent=styles["Normal"],
    fontName="Helvetica",
    fontSize=9,
    leading=14,
    textColor=BRAND_BLUE,
)
style_regular_small = ParagraphStyle(
    name="InvoiceBlue-Small",
    parent=styles["Normal"],
    fontName="Helvetica",
    fontSize=7,
    leading=12,
    textColor=BRAND_BLUE,
)
style_bold = ParagraphStyle(
    name="InvoiceBlue-Bold",
    parent=styles["Normal"],
    fontName="Helvetica-Bold",
    fontSize=9,
    leading=14,
    textColor=BRAND_BLUE,
)
style_bold_center = ParagraphStyle(
    name="InvoiceBlue-Center",
    parent=style_bold,
    alignment=TA_CENTER,
)
style_bold_right_larger = ParagraphStyle(
    name="InvoiceBlue-Right-Larger",
    parent=style_bold,
    fontSize=11,
    leading=14,
    alignment=TA_RIGHT,
)
style_right = ParagraphStyle(
    name="InvoiceBlue-Right",
    parent=style_regular,
    alignment=TA_RIGHT,
)
style_left = ParagraphStyle(
    name="InvoiceBlue-Left",
    parent=style_regular,
    alignment=TA_LEFT,
)
style_bold_right = ParagraphStyle(
    name="InvoiceBlue-Bold-Right",
    parent=style_bold,
    alignment=TA_RIGHT,
)
style_bold_left = ParagraphStyle(
    name="InvoiceBlue-Bold-Left",
    parent=style_bold,
    alignment=TA_LEFT,
)

style_logo_text = ParagraphStyle(
    name="InvoiceBlue-Logo-Text",
    parent=style_bold,
    fontSize=18,
    leading=22,
)

# logo, or the business name if there isn't one
if logo_file:
    logo = Image(
        logo_file,
        width=1.9*inch,
        height=0.56*inch,
        kind="proportional",
        hAlign="LEFT",
    )
else:
    logo = Paragraph(business_name, style_logo_text)
# ===== END - Styles =====

# top_bar
top_bar = Table(
    [[""]],
    colWidths=[doc.width],
    rowHeights=[0.14*inch],
)
top_bar.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, -1), BRAND_TEAL),
]))

# date_block
date_block = Table(
    [
        [
            Paragraph("Date", style_bold),
            Paragraph(invoice_date, style_right),
        ],
        [
            Paragraph("Invoice #", style_bold),
            Paragraph(invoice_number, style_right),
        ],
    ],
    colWidths=[80, 88],
    rowHeights=[0.2*inch, 0.2*inch],
    hAlign="RIGHT",
)
date_block.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ("RIGHTPADDING", (0, 0), (-1, -1), 20),
    ("TOPPADDING", (0, 0), (-1, -1), 10),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.blue),
]))

# header_upper
header_upper = Table(
    [[logo, date_block]],
    colWidths=[doc.width - 2.15*inch, 2.15*inch],
)
header_upper.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.red),
    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
]))

# header_lower
header_lower = Table(
    [
        [
            Paragraph("Client", style_bold),
            Paragraph("Payable To", style_bold),
            Paragraph("Payment Terms", style_bold),
        ],
        [
            Paragraph(client_name, style_regular),
            Paragraph(payable_to, style_regular),
            Paragraph(payment_terms, style_regular),
        ],
    ],
    colWidths=[3.0*inch, 2.5*inch, 1.5*inch],
    rowHeights=[0.2*inch, 0.3*inch],
)
header_lower.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ("LINEBELOW", (0, -1), (-1, -1), 2, BRAND_TEAL),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.blue),
]))

# info_block
info_block = Table(
    [
        [
            [
                Paragraph(business_tag, style_bold),
                Paragraph(f"{business_location} | {business_phone}", style_regular),
                Paragraph(f"{website} | {business_email}", style_regular),
            ]
        ],
    ],
    colWidths=[doc.width],
)
info_block.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ("TOPPADDING", (0, 0), (-1, -1), 0),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.blue),
]))
# ===== END - Format invoice elements =====

# ===== BEGIN - Line Items Table =====
# ===== Step 1: start the list with just the header row =====
rows = [
        [
            Paragraph("Dates", style_bold_center),
            Paragraph("Location", style_bold_center),
            Paragraph("Scope Of Work", style_bold_center),
            Paragraph("Job Code", style_bold_center),
            Paragraph("Price", style_bold_center),
        ]
]

# ===== The data: one tuple per line item =====
line_items = []
for row in range(48, 61):
    if not sheet[f"C{row}"].value:
        continue
    line_items.append(
        (
            read_text(f"B{row}"),
            read_text(f"C{row}"),
            read_text(f"D{row}"),
            read_text(f"H{row}"),
            read_number(f"I{row}"),
        )
    )

# ===== Step 2: add one row per line item =====
line_items_subtotal = Decimal("0.00")
for dates, location, scope, job_code, price in line_items:
    # print(dates, location, scope, job_code, price) # loop through to confirm
    rows.append(
        [
            Paragraph(dates, style_regular),
            Paragraph(location, style_regular),
            Paragraph(scope, style_regular),
            Paragraph(job_code, style_right),
            Paragraph(f"${price:,.2f}", style_right),
        ],
    )
    line_items_subtotal += price

# ===== Step 3: add blank rows until there are TOTAL_ROWS data rows =====
for _ in range(TOTAL_ROWS - len(line_items)):
    rows.append(["", "", "", "", ""])

# ===== Step 3b: Sub Total row =====
rows.append(
    [
        "",
        "",
        "",
        Paragraph("Sub Total", style_bold_center),
        Paragraph(f"${line_items_subtotal:,.2f}", style_bold_right),
    ]
)

# ===== Step 4: hand the finished list to Table ====
line_items_table = Table(
    rows,
    colWidths=[
    0.85*inch, 1.65*inch,
    2.7*inch, 0.75*inch,
    doc.width - (0.85 + 1.65 + 2.7 + 0.75)*inch,
],
)
line_items_table.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    # Data rows: alternate white and light gray, starting at row 1
    ("ROWBACKGROUNDS", (0, 1), (-1, -2), [LIGHT_GRAY, colors.white]),
    # Table grid
    ("GRID", (0, 1), (-1, -2), 0.5, GRID_GRAY),
]))
# ===== END - Line Items Table =====

# ==== BEGIN - Charges Table =====
# ===== Step 1: start the list with just the header row =====
charge_rows = [
    [
        Paragraph("Additional Charges", style_bold),
        "",
        "",
    ]
]

# ===== The data: one tuple per charge =====
additional_charges = [
    ("Mileage", mileage_note, mileage_total),
    ("Per Diem", per_diem_note, per_diem_total),
    ("Supplies", supplies_note, supplies_total),
    (
        "Priority Service",
        priority_service_note,
        priority_service_total
    ),
    ("Adjustments", adjustments_note, adjustments_total),
]

# ===== Step 2: add one row per charge =====
charges_subtotal = Decimal("0.00")
for label, note, amount in additional_charges:
    # print(label, note, amount) # loop through to confirm
    charge_rows.append(
        [
            Paragraph(label, style_regular),
            Paragraph(note, style_right),
            Paragraph(f"${amount:,.2f}", style_right),
        ]
    )
    charges_subtotal += amount

# ===== Step 3: Sub Total row =====
charge_rows.append(
    [
        Paragraph(f"INTCode&nbsp;&nbsp;{total_hours}-{billable_miles}", style_regular_small),
        Paragraph("Sub Total", style_bold_right),
        Paragraph(f"${charges_subtotal:,.2f}", style_bold_right),
    ]
)

# ===== Step 4: hand the finished list to Table ====
charges_table = Table(
    charge_rows,
    colWidths=[
        1.55*inch,
        4.0*inch,
        doc.width - (1.55 + 4.0)*inch,
    ],
)
charges_table.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("LEFTPADDING", (0, 0), (-1, -1), 3),
    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    # Data rows: alternate white and light gray, starting at row 1
    ("ROWBACKGROUNDS", (0, 1), (-1, -2), [LIGHT_GRAY, colors.white]),
    # Table grid
    ("GRID", (0, 1), (-1, -2), 0.5, GRID_GRAY),
]))
# ===== END - Charges Table =====

# ===== BEGIN - Balance Due Table =====
# calculate final total
final_total = line_items_subtotal + charges_subtotal

# build the table
balance_due = Table(
    [
        [
            Paragraph("BALANCE DUE", style_bold_right),
            Paragraph(f"${final_total:,.2f}", style_bold_right_larger),
        ],
    ],
    colWidths=[doc.width - (1.20 + 2.0 + 1.75)*inch, 1.45*inch],
    rowHeights=[0.6*inch]
)
balance_due.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ("TOPPADDING", (0, 0), (-1, -1), 0),
    ("ALIGN", (0, 0), (-1, -1), "RIGHT"),
    ("BACKGROUND", (0, 0), (-1, -1), LIGHT_GRAY),
    ("BOX", (0, 0), (-1, -1), 0.5, GRID_GRAY),
    ("INNERGRID", (0, 0), (-1, -1), 0.5, GRID_GRAY),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.green),
]))
# ===== END - Balance Due Table =====

# ===== BEGIN - Payment Box =====
half = doc.width / 2
PAY_GAP = 12
payment_box = Table(
    [ 
        [
            Paragraph("Payment Instructions", style_bold_left),
            ""
        ],
        [
            Paragraph("METHOD", style_bold_left),
            Paragraph(payment_method, style_left),
        ],
        [

            Paragraph("ZELLE EMAIL", style_bold_left),
            Paragraph(zelle_email, style_left),
        ],
    ],
    colWidths=[1.0*inch, half - 1.0*inch - PAY_GAP],
    rowHeights=[0.3*inch, 0.3*inch, 0.3*inch]
)
payment_box.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("LEFTPADDING", (0, 0), (-1, -1), 6),
    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
    ("TOPPADDING", (0, 0), (-1, -1), 0),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ("SPAN", (0, 0), (-1, 0)),
    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
    ("BACKGROUND", (0, -2), (-1, -1), LIGHT_GRAY),
    ("BOX", (0, -2), (-1, -1), 0.5, GRID_GRAY),
    ("INNERGRID", (0, -2), (-1, -1), 0.5, GRID_GRAY),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.blue),
]))
# ===== END - Payment Box =====

# ===== BEGIN - Payment and Balance =====
payment_and_balance = Table(
    [[payment_box, balance_due]],
    colWidths=[doc.width - (2.0 + 1.5)*inch, 3.5*inch],
)
payment_and_balance.setStyle(TableStyle([
    ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
    ("ALIGN", (0, 0), (-1, -1), "LEFT"),
    ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ("RIGHTPADDING", (0, 0), (-1, -1), 0),
    ("RIGHTPADDING", (0, 0), (0, 0), PAY_GAP),
    # ("GRID", (0, 0), (-1, -1), 0.5, colors.red),
]))
# ===== END - Payment and Balance =====

# ===== BEGIN - The footer =====
def draw_footer(canvas, doc):
    canvas.saveState()
    canvas.setFillColor(BRAND_TEAL)
    canvas.rect(doc.leftMargin, 0.3*inch, doc.width, 0.25*inch, fill=1, stroke=0)
    canvas.setFillColor(colors.white)
    canvas.setFont("Helvetica-Bold", 9)
    canvas.drawCentredString(
        doc.leftMargin + doc.width / 2, 0.3*inch + 0.125*inch - 3,
        "Thank You For Your Business"
)
    canvas.restoreState()

# ===== END - The footer =====

# Build the invoice
story = []
story.append(top_bar)
story.append(Spacer(1, 12))
story.append(header_upper)
story.append(info_block)
story.append(Spacer(1, 20))
story.append(header_lower)
story.append(Spacer(1, 20))
story.append(line_items_table)
story.append(Spacer(1, 15))
story.append(charges_table)
story.append(payment_and_balance)
doc.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)

# Fail check
# print(doc.width / inch)
# print("PDF build ok")