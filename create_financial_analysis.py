"""
Script to create a comprehensive Excel template for Indian IT companies financial analysis.
Includes revenue and employee benefit expense tracking with growth calculations.
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from datetime import datetime

# Create workbook
wb = Workbook()

# ============================================================================
# SHEET 1: Company List with Investor Relations Links
# ============================================================================
ws_companies = wb.active
ws_companies.title = "Company List"

# Header styling
header_font = Font(bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Companies with market cap > 50,000 crore (as of Jan 2026)
companies = [
    # Specified IT companies
    ("TCS", "Tata Consultancy Services", "IT Services", 1039000, "https://www.tcs.com/investor-relations/financial-statements"),
    ("Infosys", "Infosys Limited", "IT Services", 627000, "https://www.infosys.com/investors/reports-filings/quarterly-results.html"),
    ("Wipro", "Wipro Limited", "IT Services", 229000, "https://www.wipro.com/investors/annual-reports/"),
    ("Mphasis", "Mphasis Limited", "IT Services", 53600, "https://www.mphasis.com/home/corporate/investors.html"),

    # Additional large cap companies (market cap > 50,000 crore)
    ("RELIANCE", "Reliance Industries", "Oil & Gas / Conglomerate", 1714000, "https://www.ril.com/ar2023-24/"),
    ("HDFCBANK", "HDFC Bank", "Banking", 1380000, "https://www.hdfcbank.com/personal/about-us/investor-relations"),
    ("BHARTIARTL", "Bharti Airtel", "Telecom", 1102000, "https://www.airtel.in/about-bharti/investor-relation"),
    ("SBIN", "State Bank of India", "Banking", 877000, "https://www.sbi.co.in/web/investor-relations/share-holders-other-information"),
    ("ICICIBANK", "ICICI Bank", "Banking", 874000, "https://www.icicibank.com/aboutus/investor-relations"),
    ("BAJFINANCE", "Bajaj Finance", "NBFC", 520000, "https://www.bajajfinserv.in/investor-relations"),
    ("HINDUNILVR", "Hindustan Unilever", "FMCG", 516000, "https://www.hul.co.in/investor-relations/"),
    ("LT", "Larsen & Toubro", "Infrastructure", 473000, "https://www.larsentoubro.com/investors/"),
    ("LIC", "Life Insurance Corporation", "Insurance", 466000, "https://licindia.in/investor-relations"),
    ("MARUTI", "Maruti Suzuki India", "Automobiles", 435000, "https://marutisuzuki.com/corporate/investors"),
    ("HCLTECH", "HCL Technologies", "IT Services", 423000, "https://www.hcltech.com/investors"),
    ("MAHINDRA", "Mahindra & Mahindra", "Automobiles", 373000, "https://www.mahindra.com/investors"),
    ("KOTAKBANK", "Kotak Mahindra Bank", "Banking", 372000, "https://www.kotak.com/en/investor-relations.html"),
    ("AXISBANK", "Axis Bank", "Banking", 372000, "https://www.axisbank.com/investor-corner"),
    ("ITC", "ITC Limited", "FMCG / Diversified", 368000, "https://www.itcportal.com/investor/index.aspx"),
    ("SUNPHARMA", "Sun Pharmaceutical", "Pharma", 357000, "https://sunpharma.com/investors/"),
    ("ULTRACEMCO", "UltraTech Cement", "Cement", 340000, "https://www.ultratechcement.com/investors"),
    ("TITAN", "Titan Company", "Consumer Durables", 324000, "https://www.titancompany.in/investors"),
    ("NTPC", "NTPC Limited", "Power", 303000, "https://www.ntpc.co.in/investors"),
    ("ONGC", "Oil & Natural Gas Corp", "Oil & Gas", 285000, "https://www.ongcindia.com/wps/wcm/connect/en/investors/home"),
    ("BAJAJFINSV", "Bajaj Finserv", "Financial Services", 283000, "https://www.bajajfinserv.in/investor-relations"),
    ("ADANIPORTS", "Adani Ports & SEZ", "Infrastructure", 283000, "https://www.adaniports.com/investors"),
    ("BEL", "Bharat Electronics", "Defence", 276000, "https://bel-india.in/investor/"),
    ("HINDZINC", "Hindustan Zinc", "Metals", 275000, "https://www.hzlindia.com/investors/"),
    ("JSWSTEEL", "JSW Steel", "Steel", 269000, "https://www.jsw.in/investors"),
    ("HAL", "Hindustan Aeronautics", "Defence", 263000, "https://hal-india.co.in/Investor%20Relations/M__91"),
    ("VEDL", "Vedanta Limited", "Metals", 249000, "https://www.vedantalimited.com/investors/investor-centre.aspx"),
    ("BAJAJ-AUTO", "Bajaj Auto", "Automobiles", 240000, "https://www.bajajauto.com/investor-relations"),
    ("COALINDIA", "Coal India", "Mining", 239000, "https://www.coalindia.in/en-us/investor.aspx"),
    ("ASIANPAINT", "Asian Paints", "Paints", 234000, "https://www.asianpaints.com/more/for-investors.html"),
]

# Headers
headers = ["S.No", "Symbol", "Company Name", "Sector", "Market Cap (Cr)", "Investor Relations URL"]
for col, header in enumerate(headers, 1):
    cell = ws_companies.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# Data rows
for row, company in enumerate(companies, 2):
    ws_companies.cell(row=row, column=1, value=row-1).border = thin_border
    ws_companies.cell(row=row, column=2, value=company[0]).border = thin_border
    ws_companies.cell(row=row, column=3, value=company[1]).border = thin_border
    ws_companies.cell(row=row, column=4, value=company[2]).border = thin_border
    ws_companies.cell(row=row, column=5, value=company[3]).border = thin_border
    ws_companies.cell(row=row, column=5).number_format = '#,##0'

    # Create hyperlink for URL
    url_cell = ws_companies.cell(row=row, column=6, value=company[4])
    url_cell.hyperlink = company[4]
    url_cell.font = Font(color="0563C1", underline="single")
    url_cell.border = thin_border

# Adjust column widths
ws_companies.column_dimensions['A'].width = 8
ws_companies.column_dimensions['B'].width = 15
ws_companies.column_dimensions['C'].width = 30
ws_companies.column_dimensions['D'].width = 20
ws_companies.column_dimensions['E'].width = 18
ws_companies.column_dimensions['F'].width = 65

# ============================================================================
# SHEET 2: Quarterly Financial Data Template
# ============================================================================
ws_data = wb.create_sheet("Quarterly Data")

# Generate quarters from Q1 FY21 (Apr 2020) to Q3 FY26 (Dec 2025)
quarters = []
for fy in range(21, 27):  # FY21 to FY26
    for q in range(1, 5):
        if fy == 26 and q > 3:  # Only up to Q3 FY26
            break
        quarters.append(f"Q{q} FY{fy}")

# Headers
ws_data.cell(row=1, column=1, value="Company")
ws_data.cell(row=1, column=2, value="Metric")
for col, quarter in enumerate(quarters, 3):
    ws_data.cell(row=1, column=col, value=quarter)

# Apply header styling
for col in range(1, len(quarters) + 3):
    cell = ws_data.cell(row=1, column=col)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# Add rows for each company with metrics
row = 2
companies_short = [c[0] for c in companies]

for company in companies_short:
    # Revenue row
    ws_data.cell(row=row, column=1, value=company).border = thin_border
    ws_data.cell(row=row, column=2, value="Revenue (Cr)").border = thin_border
    for col in range(3, len(quarters) + 3):
        ws_data.cell(row=row, column=col).border = thin_border
    row += 1

    # Employee Benefit Expense row
    ws_data.cell(row=row, column=1, value=company).border = thin_border
    ws_data.cell(row=row, column=2, value="Employee Benefit Expense (Cr)").border = thin_border
    for col in range(3, len(quarters) + 3):
        ws_data.cell(row=row, column=col).border = thin_border
    row += 1

# Add number formatting
for r in range(2, row):
    for c in range(3, len(quarters) + 3):
        ws_data.cell(row=r, column=c).number_format = '#,##0.00'

# Adjust column widths
ws_data.column_dimensions['A'].width = 15
ws_data.column_dimensions['B'].width = 30
for col in range(3, len(quarters) + 3):
    ws_data.column_dimensions[get_column_letter(col)].width = 12

# ============================================================================
# SHEET 3: Growth Calculations (with formulas)
# ============================================================================
ws_growth = wb.create_sheet("Growth Analysis")

# Headers
headers = ["Company", "Metric"] + quarters[1:]  # Start from Q2 for growth
for col, header in enumerate(["Company", "Metric"] + quarters[1:], 1):
    cell = ws_growth.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# Growth formulas - referencing Quarterly Data sheet
row = 2
for idx, company in enumerate(companies_short):
    base_row_rev = 2 + (idx * 2)  # Revenue row in Quarterly Data
    base_row_emp = 3 + (idx * 2)  # Employee Benefit row in Quarterly Data

    # Revenue QoQ Growth %
    ws_growth.cell(row=row, column=1, value=company).border = thin_border
    ws_growth.cell(row=row, column=2, value="Revenue QoQ Growth %").border = thin_border
    for q_idx in range(len(quarters) - 1):
        col_letter_curr = get_column_letter(q_idx + 4)  # Current quarter in Quarterly Data
        col_letter_prev = get_column_letter(q_idx + 3)  # Previous quarter
        formula = f"=IF(AND('Quarterly Data'!{col_letter_prev}{base_row_rev}<>0,'Quarterly Data'!{col_letter_curr}{base_row_rev}<>\"\"),('Quarterly Data'!{col_letter_curr}{base_row_rev}-'Quarterly Data'!{col_letter_prev}{base_row_rev})/'Quarterly Data'!{col_letter_prev}{base_row_rev}*100,\"\")"
        cell = ws_growth.cell(row=row, column=q_idx + 3, value=formula)
        cell.number_format = '0.00%' if False else '0.00'
        cell.border = thin_border
    row += 1

    # Employee Benefit Expense QoQ Growth %
    ws_growth.cell(row=row, column=1, value=company).border = thin_border
    ws_growth.cell(row=row, column=2, value="Emp Benefit Expense QoQ Growth %").border = thin_border
    for q_idx in range(len(quarters) - 1):
        col_letter_curr = get_column_letter(q_idx + 4)
        col_letter_prev = get_column_letter(q_idx + 3)
        formula = f"=IF(AND('Quarterly Data'!{col_letter_prev}{base_row_emp}<>0,'Quarterly Data'!{col_letter_curr}{base_row_emp}<>\"\"),('Quarterly Data'!{col_letter_curr}{base_row_emp}-'Quarterly Data'!{col_letter_prev}{base_row_emp})/'Quarterly Data'!{col_letter_prev}{base_row_emp}*100,\"\")"
        cell = ws_growth.cell(row=row, column=q_idx + 3, value=formula)
        cell.number_format = '0.00'
        cell.border = thin_border
    row += 1

    # Employee Benefit as % of Revenue
    ws_growth.cell(row=row, column=1, value=company).border = thin_border
    ws_growth.cell(row=row, column=2, value="Emp Benefit as % of Revenue").border = thin_border
    for q_idx in range(len(quarters) - 1):
        col_letter = get_column_letter(q_idx + 4)
        formula = f"=IF(AND('Quarterly Data'!{col_letter}{base_row_rev}<>0,'Quarterly Data'!{col_letter}{base_row_emp}<>\"\"),'Quarterly Data'!{col_letter}{base_row_emp}/'Quarterly Data'!{col_letter}{base_row_rev}*100,\"\")"
        cell = ws_growth.cell(row=row, column=q_idx + 3, value=formula)
        cell.number_format = '0.00'
        cell.border = thin_border
    row += 1

# Adjust column widths
ws_growth.column_dimensions['A'].width = 15
ws_growth.column_dimensions['B'].width = 35
for col in range(3, len(quarters) + 2):
    ws_growth.column_dimensions[get_column_letter(col)].width = 12

# ============================================================================
# SHEET 4: Annual Summary Data (What I found from research)
# ============================================================================
ws_annual = wb.create_sheet("Annual Data (Reference)")

# Headers
annual_headers = ["Company", "Metric", "FY20", "FY21", "FY22", "FY23", "FY24", "FY25"]
for col, header in enumerate(annual_headers, 1):
    cell = ws_annual.cell(row=1, column=col, value=header)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center")
    cell.border = thin_border

# Known annual data from research
annual_data = [
    # TCS data
    ("TCS", "Revenue (Cr)", 156949, 167311, 191754, 225458, 240893, 259286),
    ("TCS", "Employee Benefit Expense (Cr)", "", 93500, 107500, 127522, 140131, ""),
    ("TCS", "Emp Benefit as % of Revenue", "", 55.9, 56.1, 56.6, 58.2, ""),

    # Infosys data
    ("Infosys", "Revenue (Cr)", 90791, 100472, 121641, 146767, 153670, 162990),
    ("Infosys", "Employee Benefit Expense (Cr)", "", "", "", 78359, 82620, ""),
    ("Infosys", "Emp Benefit as % of Revenue", "", "", "", 53.4, 53.8, ""),

    # Wipro data
    ("Wipro", "Revenue (Cr)", 61034, 62461, 79298, 90488, 89818, ""),
    ("Wipro", "Employee Benefit Expense (Cr)", "", "", "", 53754, 54930, ""),
    ("Wipro", "Emp Benefit as % of Revenue", "", "", "", 59.4, 61.2, ""),

    # Mphasis data
    ("Mphasis", "Revenue (Cr)", 9538, 10326, 12390, 13364, 13279, ""),
    ("Mphasis", "Employee Benefit Expense (Cr)", "", "", "", "", "", ""),
    ("Mphasis", "Emp Benefit as % of Revenue", "", "", "", "", "", ""),

    # HCL Tech data
    ("HCLTECH", "Revenue (Cr)", 70676, 75379, 85651, 101456, 109913, ""),
    ("HCLTECH", "Employee Benefit Expense (Cr)", "", "", "", "", "", ""),
    ("HCLTECH", "Emp Benefit as % of Revenue", "", "", "", "", "", ""),
]

for row_idx, data in enumerate(annual_data, 2):
    for col_idx, value in enumerate(data, 1):
        cell = ws_annual.cell(row=row_idx, column=col_idx, value=value if value != "" else None)
        cell.border = thin_border
        if col_idx > 2 and value != "":
            cell.number_format = '#,##0.00' if isinstance(value, float) else '#,##0'

# Adjust column widths
ws_annual.column_dimensions['A'].width = 15
ws_annual.column_dimensions['B'].width = 30
for col in range(3, 9):
    ws_annual.column_dimensions[get_column_letter(col)].width = 15

# ============================================================================
# SHEET 5: Data Sources & Instructions
# ============================================================================
ws_help = wb.create_sheet("Instructions")

instructions = [
    ("HOW TO USE THIS TEMPLATE", ""),
    ("", ""),
    ("Step 1: Download Quarterly Reports", ""),
    ("Go to each company's Investor Relations page (see 'Company List' sheet)", ""),
    ("Download quarterly results/financial statements from Q1 FY21 to Q3 FY26", ""),
    ("", ""),
    ("Step 2: Find Employee Benefit Expense", ""),
    ("In the quarterly results PDF, look for:", ""),
    ("- 'Statement of Profit and Loss' section", ""),
    ("- 'Employee Benefits Expense' or 'Employee Cost' line item", ""),
    ("- Usually found under 'Expenses' section", ""),
    ("", ""),
    ("Step 3: Enter Data", ""),
    ("Go to 'Quarterly Data' sheet", ""),
    ("Enter Revenue and Employee Benefit Expense for each quarter", ""),
    ("The 'Growth Analysis' sheet will auto-calculate:", ""),
    ("  - Quarter-over-Quarter Revenue Growth %", ""),
    ("  - Quarter-over-Quarter Employee Benefit Expense Growth %", ""),
    ("  - Employee Benefit Expense as % of Revenue", ""),
    ("", ""),
    ("DATA SOURCES:", ""),
    ("- BSE India: https://www.bseindia.com/corporates/ann.html", ""),
    ("- NSE India: https://www.nseindia.com/companies-listing/corporate-filings-financial-results", ""),
    ("- Screener.in: https://www.screener.in/ (for revenue data)", ""),
    ("", ""),
    ("NOTES:", ""),
    ("- Indian fiscal year runs Apr-Mar (FY21 = Apr 2020 to Mar 2021)", ""),
    ("- Q1 = Apr-Jun, Q2 = Jul-Sep, Q3 = Oct-Dec, Q4 = Jan-Mar", ""),
    ("- All figures should be in INR Crores", ""),
    ("- Some companies report in millions - divide by 10 to convert to crores", ""),
    ("", ""),
    ("ALTERNATIVE: Paid Data Sources", ""),
    ("For bulk data extraction, consider:", ""),
    ("- Ace Equity (https://www.acekp.in/)", ""),
    ("- Capitaline (https://www.capitaline.com/)", ""),
    ("- Bloomberg Terminal", ""),
]

for row_idx, (text, _) in enumerate(instructions, 1):
    cell = ws_help.cell(row=row_idx, column=1, value=text)
    if row_idx == 1:
        cell.font = Font(bold=True, size=14)
    elif text.startswith("Step") or text.startswith("DATA") or text.startswith("NOTES") or text.startswith("ALTERNATIVE"):
        cell.font = Font(bold=True)

ws_help.column_dimensions['A'].width = 80

# Save workbook
output_path = "/home/user/First-try-repository/Indian_Companies_Financial_Analysis.xlsx"
wb.save(output_path)
print(f"Excel file created: {output_path}")
print(f"Sheets created: {wb.sheetnames}")
print(f"Total companies: {len(companies)}")
print(f"Quarters covered: {quarters[0]} to {quarters[-1]}")
