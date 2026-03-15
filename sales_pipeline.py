"""
Lab 10: Automated Multi-Format Sales Report Pipeline
Extract → Transform → Generate → Deliver
"""

import os
import smtplib
import pandas as pd
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from jinja2 import Template
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph,
    Spacer, HRFlowable, Image
)
from reportlab.graphics.shapes import Drawing, Rect, String
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics import renderPDF
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders

# ─── CONFIGURATION ────────────────────────────────────────────────────────────
REPORTS_DIR = "reports"
TODAY = date.today().strftime("%Y-%m-%d")

# ─── STEP 1: EXTRACT ──────────────────────────────────────────────────────────
def extract_data() -> pd.DataFrame:
    """
    Simulates extracting raw sales data from a source system (DB / CSV / API).
    In production this would query a database or read from an S3 bucket.
    """
    raw = {
        "Month":      ["Jan","Jan","Jan","Jan","Jan",
                        "Feb","Feb","Feb","Feb","Feb",
                        "Mar","Mar","Mar","Mar","Mar",
                        "Apr","Apr","Apr","Apr","Apr",
                        "May","May","May","May","May",
                        "Jun","Jun","Jun","Jun","Jun"],
        "Product":    ["Laptop","Monitor","Keyboard","Mouse","Headset"] * 6,
        "Units_Sold": [120,85,200,310,95,
                       135,90,220,290,110,
                       150,100,180,340,125,
                       145,88,195,320,105,
                       160,95,210,355,130,
                       155,102,225,375,140],
        "Unit_Price": [999,349,79,29,149,
                       999,349,79,29,149,
                       999,349,79,29,149,
                       999,349,79,29,149,
                       999,349,79,29,149,
                       999,349,79,29,149],
        "Region":     ["North","South","East","West","North",
                       "South","East","West","North","South",
                       "East","West","North","South","East",
                       "West","North","South","East","West",
                       "North","South","East","West","North",
                       "South","East","West","North","South"],
    }
    df = pd.DataFrame(raw)
    print(f"[EXTRACT] Loaded {len(df)} raw sales records across "
          f"{df['Product'].nunique()} products and {df['Month'].nunique()} months.")
    return df


# ─── STEP 2: TRANSFORM ────────────────────────────────────────────────────────
def transform_data(df: pd.DataFrame):
    """
    Calculates Revenue, builds product summary and monthly totals.
    All derived metrics are computed here once, ensuring consistency
    across every output format.
    """
    # Calculate Revenue
    df = df.copy()
    df["Revenue"] = df["Units_Sold"] * df["Unit_Price"]

    # Product summary
    product_summary = (
        df.groupby("Product")
          .agg(
              Total_Units   = ("Units_Sold", "sum"),
              Total_Revenue = ("Revenue",    "sum"),
              Avg_Price     = ("Unit_Price", "mean"),
          )
          .reset_index()
    )
    total_rev = product_summary["Total_Revenue"].sum()
    product_summary["Revenue_Share_%"] = (
        product_summary["Total_Revenue"] / total_rev * 100
    ).round(2)

    # Monthly totals (preserve calendar order)
    month_order = ["Jan","Feb","Mar","Apr","May","Jun",
                   "Jul","Aug","Sep","Oct","Nov","Dec"]
    monthly = (
        df.groupby("Month")["Revenue"]
          .sum()
          .reindex([m for m in month_order if m in df["Month"].unique()])
          .reset_index()
          .rename(columns={"Revenue": "Monthly_Revenue"})
    )

    print(f"[TRANSFORM] Product summary: {len(product_summary)} rows | "
          f"Monthly totals: {len(monthly)} months | "
          f"Grand total revenue: ${total_rev:,.2f}")
    return df, product_summary, monthly


# ─── STEP 3A: GENERATE EXCEL ──────────────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", start_color="1F4E79")
ALT_FILL     = PatternFill("solid", start_color="D6E4F0")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
BODY_FONT    = Font(name="Arial", size=10)
TITLE_FONT   = Font(bold=True, name="Arial", size=14, color="1F4E79")
THIN_BORDER  = Border(
    left   = Side(style="thin", color="BFBFBF"),
    right  = Side(style="thin", color="BFBFBF"),
    top    = Side(style="thin", color="BFBFBF"),
    bottom = Side(style="thin", color="BFBFBF"),
)

def _style_header_row(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill   = HEADER_FILL
        cell.font   = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

def _style_data_row(ws, row, cols, alt=False):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        if alt:
            cell.fill = ALT_FILL
        cell.font   = BODY_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(vertical="center")

def generate_excel(df: pd.DataFrame,
                   product_summary: pd.DataFrame,
                   monthly: pd.DataFrame,
                   filepath: str):
    wb = Workbook()

    # ── Sheet 1: Raw Sales Data ────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Raw Sales Data"
    ws1.sheet_view.showGridLines = False
    ws1.row_dimensions[1].height = 22
    ws1.row_dimensions[2].height = 20

    ws1["A1"] = "Sales Report — Raw Data"
    ws1["A1"].font = TITLE_FONT
    ws1.merge_cells("A1:F1")
    ws1["A1"].alignment = Alignment(horizontal="center")

    headers = ["Month", "Product", "Units Sold", "Unit Price ($)", "Region", "Revenue ($)"]
    for col, h in enumerate(headers, 1):
        ws1.cell(row=2, column=col, value=h)
    _style_header_row(ws1, 2, len(headers))

    col_widths = [10, 14, 13, 15, 10, 15]
    for i, w in enumerate(col_widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    for r_idx, row in enumerate(df.itertuples(index=False), 3):
        ws1.cell(r_idx, 1, row.Month)
        ws1.cell(r_idx, 2, row.Product)
        ws1.cell(r_idx, 3, row.Units_Sold)
        ws1.cell(r_idx, 4, row.Unit_Price)
        ws1.cell(r_idx, 5, row.Region)
        ws1.cell(r_idx, 6, f"=C{r_idx}*D{r_idx}")   # formula, not hard-coded
        _style_data_row(ws1, r_idx, 6, alt=(r_idx % 2 == 0))
        for col in [3, 4, 6]:
            ws1.cell(r_idx, col).number_format = "#,##0.00"

    # Totals row
    total_row = len(df) + 3
    ws1.cell(total_row, 2, "TOTAL").font = Font(bold=True, name="Arial")
    ws1.cell(total_row, 3, f"=SUM(C3:C{total_row-1})").number_format = "#,##0"
    ws1.cell(total_row, 6, f"=SUM(F3:F{total_row-1})").number_format = "#,##0.00"
    ws1.cell(total_row, 3).font = Font(bold=True, name="Arial")
    ws1.cell(total_row, 6).font = Font(bold=True, name="Arial")

    # ── Sheet 2: Product Summary ───────────────────────────────────────────
    ws2 = wb.create_sheet("Product Summary")
    ws2.sheet_view.showGridLines = False

    ws2["A1"] = "Product Summary"
    ws2["A1"].font = TITLE_FONT
    ws2.merge_cells("A1:E1")
    ws2["A1"].alignment = Alignment(horizontal="center")

    headers2 = ["Product", "Total Units", "Total Revenue ($)",
                "Avg Unit Price ($)", "Revenue Share (%)"]
    for col, h in enumerate(headers2, 1):
        ws2.cell(2, col, h)
    _style_header_row(ws2, 2, len(headers2))
    ws2.column_dimensions["A"].width = 14
    for c in ["B","C","D","E"]:
        ws2.column_dimensions[c].width = 20

    for r_idx, row in enumerate(product_summary.itertuples(index=False), 3):
        ws2.cell(r_idx, 1, row.Product)
        ws2.cell(r_idx, 2, row.Total_Units)
        ws2.cell(r_idx, 3, row.Total_Revenue)
        ws2.cell(r_idx, 4, row.Avg_Price)
        ws2.cell(r_idx, 5, getattr(row, "Revenue_Share_%", 0))
        _style_data_row(ws2, r_idx, 5, alt=(r_idx % 2 == 0))
        ws2.cell(r_idx, 2).number_format = "#,##0"
        ws2.cell(r_idx, 3).number_format = "#,##0.00"
        ws2.cell(r_idx, 4).number_format = "#,##0.00"
        ws2.cell(r_idx, 5).number_format = "0.00%"
        share = getattr(row, "Revenue_Share_%", 0)
        ws2.cell(r_idx, 5).value = share / 100  # store as fraction

    # ── Sheet 3: Monthly Revenue ───────────────────────────────────────────
    ws3 = wb.create_sheet("Monthly Revenue")
    ws3.sheet_view.showGridLines = False
    ws3["A1"] = "Monthly Revenue"
    ws3["A1"].font = TITLE_FONT
    ws3.merge_cells("A1:B1")
    ws3["A1"].alignment = Alignment(horizontal="center")

    for col, h in enumerate(["Month", "Revenue ($)"], 1):
        ws3.cell(2, col, h)
    _style_header_row(ws3, 2, 2)
    ws3.column_dimensions["A"].width = 12
    ws3.column_dimensions["B"].width = 18

    for r_idx, row in enumerate(monthly.itertuples(index=False), 3):
        ws3.cell(r_idx, 1, row.Month)
        ws3.cell(r_idx, 2, row.Monthly_Revenue)
        _style_data_row(ws3, r_idx, 2, alt=(r_idx % 2 == 0))
        ws3.cell(r_idx, 2).number_format = "#,##0.00"

    wb.save(filepath)
    print(f"[GENERATE] Excel saved → {filepath}")


# ─── STEP 3B: GENERATE HTML ───────────────────────────────────────────────────
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Sales Report {{ date }}</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: 'Segoe UI', Arial, sans-serif; background: #f4f6f9;
         color: #333; padding: 30px; }
  .container { max-width: 960px; margin: auto; background: #fff;
               border-radius: 10px; box-shadow: 0 4px 20px rgba(0,0,0,.1);
               overflow: hidden; }
  .header { background: linear-gradient(135deg, #1F4E79, #2E75B6);
            color: #fff; padding: 30px 40px; }
  .header h1 { font-size: 26px; letter-spacing: 1px; }
  .header p  { font-size: 13px; opacity: .8; margin-top: 6px; }
  .section   { padding: 28px 40px; }
  .section h2 { font-size: 16px; color: #1F4E79; border-bottom: 2px solid #2E75B6;
                padding-bottom: 6px; margin-bottom: 16px; }
  table      { width: 100%; border-collapse: collapse; font-size: 13px; }
  th         { background: #1F4E79; color: #fff; padding: 10px 14px;
               text-align: center; font-weight: 600; }
  td         { padding: 9px 14px; text-align: center; border-bottom: 1px solid #e8ecf0; }
  tr:nth-child(even) td { background: #EBF3FB; }
  tr:hover td { background: #D6EAFF; }
  .num       { text-align: right; }
  .summary-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px;
                  margin-bottom: 28px; }
  .kpi-card { background: linear-gradient(135deg, #2E75B6, #1F4E79);
              color: #fff; border-radius: 8px; padding: 18px; text-align: center; }
  .kpi-card .val { font-size: 22px; font-weight: 700; }
  .kpi-card .lbl { font-size: 11px; opacity: .8; margin-top: 4px; }
  .footer { background: #f0f4f8; text-align: center; padding: 14px;
            font-size: 11px; color: #888; }
</style>
</head>
<body>
<div class="container">
  <div class="header">
    <h1>📊 Automated Sales Report</h1>
    <p>Generated on {{ date }} &nbsp;|&nbsp; Pipeline: Extract → Transform → Generate → Deliver</p>
  </div>

  <div class="section">
    <div class="summary-grid">
      <div class="kpi-card">
        <div class="val">${{ "{:,.0f}".format(grand_total) }}</div>
        <div class="lbl">Total Revenue</div>
      </div>
      <div class="kpi-card">
        <div class="val">{{ total_units }}</div>
        <div class="lbl">Total Units Sold</div>
      </div>
      <div class="kpi-card">
        <div class="val">{{ num_products }}</div>
        <div class="lbl">Products</div>
      </div>
    </div>

    <h2>Product Summary</h2>
    <table>
      <thead>
        <tr>
          <th>Product</th>
          <th>Total Units</th>
          <th>Total Revenue</th>
          <th>Avg Unit Price</th>
          <th>Revenue Share (%)</th>
        </tr>
      </thead>
      <tbody>
        {% for row in product_summary %}
        <tr>
          <td>{{ row.Product }}</td>
          <td>{{ "{:,}".format(row.Total_Units) }}</td>
          <td class="num">${{ "{:,.2f}".format(row.Total_Revenue) }}</td>
          <td class="num">${{ "{:.2f}".format(row.Avg_Price) }}</td>
          <td>{{ "{:.2f}".format(row['Revenue_Share_%']) }}%</td>
        </tr>
        {% endfor %}
      </tbody>
    </table>
  </div>

  <div class="section">
    <h2>Monthly Revenue</h2>
    <table>
      <thead>
        <tr><th>Month</th><th>Revenue</th></tr>
      </thead>
      <tbody>
        {% for row in monthly %}
        <tr>
          <td>{{ row.Month }}</td>
          <td class="num">${{ "{:,.2f}".format(row.Monthly_Revenue) }}</td>
        </tr>
        {% endfor %}
        <tr style="font-weight:700; background:#1F4E79; color:#fff;">
          <td>TOTAL</td>
          <td class="num">${{ "{:,.2f}".format(grand_total) }}</td>
        </tr>
      </tbody>
    </table>
  </div>

  <div class="footer">Auto-generated by Sales Report Pipeline &copy; {{ date[:4] }}</div>
</div>
</body>
</html>
"""

def generate_html(product_summary: pd.DataFrame,
                  monthly: pd.DataFrame,
                  filepath: str):
    tmpl = Template(HTML_TEMPLATE)
    html = tmpl.render(
        date            = TODAY,
        product_summary = product_summary.to_dict("records"),
        monthly         = monthly.to_dict("records"),
        grand_total     = product_summary["Total_Revenue"].sum(),
        total_units     = f"{product_summary['Total_Units'].sum():,}",
        num_products    = len(product_summary),
    )
    with open(filepath, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[GENERATE] HTML  saved → {filepath}")


# ─── STEP 3C: GENERATE PDF ────────────────────────────────────────────────────
def _make_bar_chart(monthly: pd.DataFrame) -> Drawing:
    """Build an embedded ReportLab bar chart of monthly revenue."""
    months   = monthly["Month"].tolist()
    revenues = monthly["Monthly_Revenue"].tolist()

    drawing = Drawing(480, 200)
    bc = VerticalBarChart()
    bc.x       = 50
    bc.y       = 30
    bc.width   = 410
    bc.height  = 150
    bc.data    = [revenues]
    bc.bars[0].fillColor = colors.HexColor("#2E75B6")

    bc.categoryAxis.categoryNames    = months
    bc.categoryAxis.labels.fontSize  = 8
    bc.categoryAxis.labels.angle     = 0
    bc.valueAxis.valueMin            = 0
    bc.valueAxis.valueMax            = max(revenues) * 1.15
    bc.valueAxis.labels.fontSize     = 8

    drawing.add(bc)

    # Y-axis label
    label = String(12, 100, "Revenue ($)", fontSize=8,
                   fillColor=colors.HexColor("#555555"))
    label.textAnchor = "middle"
    drawing.add(label)
    return drawing

def generate_pdf(product_summary: pd.DataFrame,
                 monthly: pd.DataFrame,
                 filepath: str):
    doc = SimpleDocTemplate(
        filepath, pagesize=letter,
        rightMargin=0.75*inch, leftMargin=0.75*inch,
        topMargin=0.75*inch, bottomMargin=0.75*inch,
    )
    styles = getSampleStyleSheet()
    BLUE   = colors.HexColor("#1F4E79")
    LBLUE  = colors.HexColor("#2E75B6")
    ALT    = colors.HexColor("#EBF3FB")
    WHITE  = colors.white

    title_style = ParagraphStyle(
        "title", parent=styles["Title"],
        fontSize=18, textColor=WHITE, spaceAfter=4,
        fontName="Helvetica-Bold",
    )
    sub_style = ParagraphStyle(
        "sub", parent=styles["Normal"],
        fontSize=9, textColor=colors.HexColor("#CCDDEE"),
    )
    sec_style = ParagraphStyle(
        "sec", parent=styles["Heading2"],
        fontSize=13, textColor=BLUE, spaceBefore=14, spaceAfter=6,
        fontName="Helvetica-Bold",
    )

    story = []

    # ── Banner ──────────────────────────────────────────────────────────────
    banner_data = [[
        Paragraph("📊  Automated Sales Report", title_style),
        Paragraph(f"Generated: {TODAY}", sub_style),
    ]]
    banner = Table(banner_data, colWidths=[4*inch, 2.75*inch])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), BLUE),
        ("VALIGN",     (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING",(0,0), (-1,-1), 14),
        ("RIGHTPADDING",(0,0),(-1,-1), 14),
        ("TOPPADDING", (0,0), (-1,-1), 14),
        ("BOTTOMPADDING",(0,0),(-1,-1), 14),
        ("ALIGN",      (1,0), (1,0),  "RIGHT"),
    ]))
    story.append(banner)
    story.append(Spacer(1, 14))

    # ── KPI row ─────────────────────────────────────────────────────────────
    grand_total  = product_summary["Total_Revenue"].sum()
    total_units  = product_summary["Total_Units"].sum()
    kpi_style = ParagraphStyle("kpi", fontSize=9, textColor=WHITE,
                                fontName="Helvetica", alignment=1)
    kpi_val   = ParagraphStyle("kpiv", fontSize=16, textColor=WHITE,
                                fontName="Helvetica-Bold", alignment=1)
    kpis = [
        [Paragraph(f"${grand_total:,.0f}", kpi_val),
         Paragraph(f"{total_units:,}",    kpi_val),
         Paragraph(f"{len(product_summary)}",     kpi_val)],
        [Paragraph("Total Revenue",  kpi_style),
         Paragraph("Total Units",    kpi_style),
         Paragraph("Products",       kpi_style)],
    ]
    kpi_tbl = Table(kpis, colWidths=[2.25*inch]*3)
    kpi_tbl.setStyle(TableStyle([
        ("BACKGROUND",   (0,0), (-1,-1), LBLUE),
        ("ROUNDEDCORNERS",(0,0),(-1,-1), [4,4,4,4]),
        ("TOPPADDING",   (0,0), (-1,-1), 10),
        ("BOTTOMPADDING",(0,0), (-1,-1), 6),
        ("ALIGN",        (0,0), (-1,-1), "CENTER"),
    ]))
    story.append(kpi_tbl)
    story.append(Spacer(1, 18))

    # ── Product Summary Table ────────────────────────────────────────────────
    story.append(Paragraph("Product Summary", sec_style))
    story.append(HRFlowable(width="100%", thickness=1, color=LBLUE))
    story.append(Spacer(1, 6))

    ps_headers = ["Product", "Total Units", "Total Revenue ($)",
                  "Avg Price ($)", "Revenue Share"]
    ps_data = [ps_headers]
    for _, row in product_summary.iterrows():
        ps_data.append([
            row["Product"],
            f"{row['Total_Units']:,}",
            f"${row['Total_Revenue']:,.2f}",
            f"${row['Avg_Price']:.2f}",
            f"{row['Revenue_Share_%']:.2f}%",
        ])
    ps_tbl = Table(ps_data, colWidths=[1.3*inch, 1.1*inch, 1.5*inch, 1.1*inch, 1.2*inch])
    ps_style_cmds = [
        ("BACKGROUND",   (0,0), (-1,0),  BLUE),
        ("TEXTCOLOR",    (0,0), (-1,0),  WHITE),
        ("FONTNAME",     (0,0), (-1,0),  "Helvetica-Bold"),
        ("FONTSIZE",     (0,0), (-1,-1), 9),
        ("ALIGN",        (0,0), (-1,-1), "CENTER"),
        ("VALIGN",       (0,0), (-1,-1), "MIDDLE"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1), [WHITE, ALT]),
        ("GRID",         (0,0), (-1,-1), 0.5, colors.HexColor("#BFBFBF")),
        ("TOPPADDING",   (0,0), (-1,-1), 6),
        ("BOTTOMPADDING",(0,0), (-1,-1), 6),
    ]
    ps_tbl.setStyle(TableStyle(ps_style_cmds))
    story.append(ps_tbl)
    story.append(Spacer(1, 18))

    # ── Monthly Revenue Table ────────────────────────────────────────────────
    story.append(Paragraph("Monthly Revenue", sec_style))
    story.append(HRFlowable(width="100%", thickness=1, color=LBLUE))
    story.append(Spacer(1, 6))

    m_data = [["Month", "Revenue ($)"]]
    for _, row in monthly.iterrows():
        m_data.append([row["Month"], f"${row['Monthly_Revenue']:,.2f}"])
    m_data.append(["TOTAL", f"${grand_total:,.2f}"])

    m_tbl = Table(m_data, colWidths=[1.5*inch, 2.5*inch])
    m_tbl.setStyle(TableStyle([
        ("BACKGROUND",    (0,0),  (-1,0),  BLUE),
        ("TEXTCOLOR",     (0,0),  (-1,0),  WHITE),
        ("FONTNAME",      (0,0),  (-1,0),  "Helvetica-Bold"),
        ("FONTNAME",      (0,-1), (-1,-1), "Helvetica-Bold"),
        ("BACKGROUND",    (0,-1), (-1,-1), colors.HexColor("#1F4E79")),
        ("TEXTCOLOR",     (0,-1), (-1,-1), WHITE),
        ("FONTSIZE",      (0,0),  (-1,-1), 9),
        ("ALIGN",         (0,0),  (-1,-1), "CENTER"),
        ("ROWBACKGROUNDS",(0,1),  (-1,-2), [WHITE, ALT]),
        ("GRID",          (0,0),  (-1,-1), 0.5, colors.HexColor("#BFBFBF")),
        ("TOPPADDING",    (0,0),  (-1,-1), 6),
        ("BOTTOMPADDING", (0,0),  (-1,-1), 6),
    ]))
    story.append(m_tbl)
    story.append(Spacer(1, 18))

    # ── Bar Chart: Monthly Revenue ───────────────────────────────────────────
    story.append(Paragraph("Monthly Revenue — Bar Chart", sec_style))
    story.append(HRFlowable(width="100%", thickness=1, color=LBLUE))
    story.append(Spacer(1, 8))
    story.append(_make_bar_chart(monthly))

    doc.build(story)
    print(f"[GENERATE] PDF   saved → {filepath}")


# ─── STEP 4: DELIVER (EMAIL) ──────────────────────────────────────────────────
def send_email(
    sender_email: str,
    sender_password: str,
    recipient_email: str,
    attachment_path: str,
    smtp_host: str = "smtp.gmail.com",
    smtp_port: int = 587,
):
    """
    Sends the report as an email attachment via SMTP/TLS.
    Credentials should come from environment variables in production.
    """
    msg = MIMEMultipart()
    msg["From"]    = sender_email
    msg["To"]      = recipient_email
    msg["Subject"] = f"📊 Sales Report — {TODAY}"

    body = (
        f"Hi,\n\n"
        f"Please find attached the automated sales report generated on {TODAY}.\n\n"
        f"This report was produced by the Multi-Format Sales Report Pipeline.\n\n"
        f"Regards,\nAutomated Report System"
    )
    msg.attach(MIMEText(body, "plain"))

    filename = os.path.basename(attachment_path)
    with open(attachment_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{filename}"')
    msg.attach(part)

    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.ehlo()
        server.starttls()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, recipient_email, msg.as_string())

    print(f"[DELIVER] Email sent to {recipient_email} with attachment: {filename}")


# ─── MAIN PIPELINE ────────────────────────────────────────────────────────────
def run_pipeline(send_mail: bool = False,
                 recipient: str = "",
                 sender: str = "",
                 password: str = ""):
    os.makedirs(REPORTS_DIR, exist_ok=True)

    # Extract
    raw_df = extract_data()

    # Transform
    df, product_summary, monthly = transform_data(raw_df)

    # Rename column for template access
    product_summary = product_summary.rename(
        columns={"Revenue_Share_%": "Revenue_Share_%"}
    )

    # Generate paths
    excel_path = os.path.join(REPORTS_DIR, f"sales_report_{TODAY}.xlsx")
    html_path  = os.path.join(REPORTS_DIR, f"sales_report_{TODAY}.html")
    pdf_path   = os.path.join(REPORTS_DIR, f"sales_report_{TODAY}.pdf")

    # Generate reports
    generate_excel(df, product_summary, monthly, excel_path)
    generate_html(product_summary, monthly, html_path)
    generate_pdf(product_summary, monthly, pdf_path)

    # Optionally deliver
    if send_mail and recipient and sender and password:
        send_email(
            sender_email     = sender,
            sender_password  = password,
            recipient_email  = recipient,
            attachment_path  = pdf_path,
        )
    else:
        print("[DELIVER] Email skipped (no credentials provided — safe for demo).")

    print(f"\n✅ Pipeline complete. Reports saved to: ./{REPORTS_DIR}/")
    return excel_path, html_path, pdf_path


if __name__ == "__main__":
    # In production: sender = os.getenv("REPORT_SENDER_EMAIL")
    #                password = os.getenv("REPORT_SENDER_PASSWORD")
    run_pipeline()
