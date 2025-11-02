import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

# Read CSV data
price_data = []
with open('Price list for HTML.csv', 'r', encoding='utf-8-sig') as f:
    reader = csv.DictReader(f)
    for row in reader:
        price_data.append(row)

# Create workbook
wb = openpyxl.Workbook()

# Remove default sheet
wb.remove(wb.active)

# Create Price List sheet
price_sheet = wb.create_sheet("Price List")
price_sheet.sheet_properties.tabColor = "667eea"

# Headers for price list
headers = ['Item Code', 'Item Name', 'Without Health Card', 'Valid Health Card (20%)']
price_sheet.append(headers)

# Style headers
header_fill = PatternFill(start_color="667eea", end_color="667eea", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
for col in range(1, 5):
    cell = price_sheet.cell(1, col)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center')

# Add data
for item in price_data:
    base_rate = float(item['Base Rate'])
    valid_card_rate = base_rate * 0.20
    price_sheet.append([
        item['Item Code'],
        item['Item Name'],
        base_rate,
        valid_card_rate
    ])

# Format columns
price_sheet.column_dimensions['A'].width = 15
price_sheet.column_dimensions['B'].width = 60
price_sheet.column_dimensions['C'].width = 22
price_sheet.column_dimensions['D'].width = 25

# Format currency columns
for row in range(2, len(price_data) + 2):
    price_sheet.cell(row, 3).number_format = '0.00" QAR"'
    price_sheet.cell(row, 4).number_format = '0.00" QAR"'

# Create Calculator/Billing sheet
calc_sheet = wb.create_sheet("Billing Calculator", 0)
calc_sheet.sheet_properties.tabColor = "764ba2"

# Title
calc_sheet.merge_cells('A1:F1')
title_cell = calc_sheet['A1']
title_cell.value = "PHARMACY BILLING CALCULATOR"
title_cell.font = Font(size=18, bold=True, color="667eea")
title_cell.alignment = Alignment(horizontal='center', vertical='center')
calc_sheet.row_dimensions[1].height = 30

# Patient Type Selection
calc_sheet.merge_cells('A3:B3')
calc_sheet['A3'] = "Patient Type:"
calc_sheet['A3'].font = Font(bold=True, size=12)
calc_sheet['A3'].alignment = Alignment(horizontal='right')

calc_sheet.merge_cells('C3:D3')
calc_sheet['C3'] = "Without Health Card"
calc_sheet['C3'].font = Font(bold=True, color="FFFFFF")
calc_sheet['C3'].alignment = Alignment(horizontal='center')

# Data validation for patient type
dv = DataValidation(type="list", formula1='"Without Health Card,Valid Health Card"', allow_blank=False)
calc_sheet.add_data_validation(dv)
dv.add('C3')

# Conditional formatting for patient type decision row (C3:D3 merged)
# Format: Purple for "Without Health Card"
fill_without_card = PatternFill(start_color="667eea", end_color="667eea", fill_type="solid")
rule_without_card = FormulaRule(formula=['$C$3="Without Health Card"'], fill=fill_without_card)

# Format: Green for "Valid Health Card"
fill_valid_card = PatternFill(start_color="28a745", end_color="28a745", fill_type="solid")
rule_valid_card = FormulaRule(formula=['$C$3="Valid Health Card"'], fill=fill_valid_card)

# Add conditional formatting rules to the merged cell range
calc_sheet.conditional_formatting.add('C3:D3', rule_without_card)
calc_sheet.conditional_formatting.add('C3:D3', rule_valid_card)

# Set initial fill (default state) for both cells in merged range
calc_sheet['C3'].fill = PatternFill(start_color="667eea", end_color="667eea", fill_type="solid")
calc_sheet['D3'].fill = PatternFill(start_color="667eea", end_color="667eea", fill_type="solid")

# Instructions
calc_sheet.merge_cells('A5:F5')
calc_sheet['A5'] = "Instructions: Select Patient Type above, then enter Item Codes and Quantities below"
calc_sheet['A5'].font = Font(italic=True, size=10, color="666666")
calc_sheet['A5'].alignment = Alignment(horizontal='center')

# Billing table headers
billing_start_row = 7
billing_headers = ['#', 'Item Code', 'Item Name', 'Unit Price', 'Quantity', 'Total']
for col, header in enumerate(billing_headers, 1):
    cell = calc_sheet.cell(billing_start_row, col)
    cell.value = header
    cell.fill = PatternFill(start_color="667eea", end_color="667eea", fill_type="solid")
    cell.font = Font(bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal='center')

# Set column widths
calc_sheet.column_dimensions['A'].width = 5
calc_sheet.column_dimensions['B'].width = 15
calc_sheet.column_dimensions['C'].width = 50
calc_sheet.column_dimensions['D'].width = 15
calc_sheet.column_dimensions['E'].width = 12
calc_sheet.column_dimensions['F'].width = 15

# Add 20 rows for items
num_rows = 20
for i in range(num_rows):
    row_num = billing_start_row + 1 + i

    # Row number
    calc_sheet.cell(row_num, 1).value = i + 1
    calc_sheet.cell(row_num, 1).alignment = Alignment(horizontal='center')

    # Item Code (user input)
    calc_sheet.cell(row_num, 2).value = ""

    # Item Name (lookup from price list)
    item_code_cell = f"B{row_num}"
    calc_sheet.cell(row_num, 3).value = f'=IF({item_code_cell}="","",IFERROR(INDEX(\'Price List\'!$B:$B,MATCH({item_code_cell},\'Price List\'!$A:$A,0)),"Item Not Found"))'

    # Unit Price (depends on patient type and item)
    patient_type_cell = "$C$3"
    calc_sheet.cell(row_num, 4).value = f'=IF({item_code_cell}="","",IFERROR(IF({patient_type_cell}="Valid Health Card",INDEX(\'Price List\'!$D:$D,MATCH({item_code_cell},\'Price List\'!$A:$A,0)),INDEX(\'Price List\'!$C:$C,MATCH({item_code_cell},\'Price List\'!$A:$A,0))),""))'
    calc_sheet.cell(row_num, 4).number_format = '0.00" QAR"'

    # Quantity (user input)
    calc_sheet.cell(row_num, 5).value = ""
    calc_sheet.cell(row_num, 5).alignment = Alignment(horizontal='center')

    # Total
    qty_cell = f"E{row_num}"
    price_cell = f"D{row_num}"
    calc_sheet.cell(row_num, 6).value = f'=IF(OR({item_code_cell}="",{qty_cell}=""),"",{qty_cell}*{price_cell})'
    calc_sheet.cell(row_num, 6).number_format = '0.00" QAR"'

# Add borders to table
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

for row in range(billing_start_row, billing_start_row + num_rows + 1):
    for col in range(1, 7):
        calc_sheet.cell(row, col).border = thin_border

# Summary section
summary_row = billing_start_row + num_rows + 2

calc_sheet.merge_cells(f'A{summary_row}:E{summary_row}')
calc_sheet.cell(summary_row, 1).value = "SUBTOTAL:"
calc_sheet.cell(summary_row, 1).font = Font(bold=True, size=12)
calc_sheet.cell(summary_row, 1).alignment = Alignment(horizontal='right')

calc_sheet.cell(summary_row, 6).value = f'=SUM(F{billing_start_row+1}:F{billing_start_row+num_rows})'
calc_sheet.cell(summary_row, 6).number_format = '0.00" QAR"'
calc_sheet.cell(summary_row, 6).font = Font(bold=True)
calc_sheet.cell(summary_row, 6).fill = PatternFill(start_color="f8f9fa", end_color="f8f9fa", fill_type="solid")

summary_row += 1
calc_sheet.merge_cells(f'A{summary_row}:E{summary_row}')
calc_sheet.cell(summary_row, 1).value = "GRAND TOTAL:"
calc_sheet.cell(summary_row, 1).font = Font(bold=True, size=14, color="667eea")
calc_sheet.cell(summary_row, 1).alignment = Alignment(horizontal='right')

calc_sheet.cell(summary_row, 6).value = f'=F{summary_row-1}'
calc_sheet.cell(summary_row, 6).number_format = '0.00" QAR"'
calc_sheet.cell(summary_row, 6).font = Font(bold=True, size=14, color="667eea")
calc_sheet.cell(summary_row, 6).fill = PatternFill(start_color="e8ecff", end_color="e8ecff", fill_type="solid")
calc_sheet.row_dimensions[summary_row].height = 25

# Watermark
watermark_row = summary_row + 2
calc_sheet.merge_cells(f'A{watermark_row}:F{watermark_row}')
calc_sheet.cell(watermark_row, 1).value = "Built by Abdurrahman Hafiz"
calc_sheet.cell(watermark_row, 1).font = Font(size=10, italic=True, color="999999")
calc_sheet.cell(watermark_row, 1).alignment = Alignment(horizontal='center')

# Save workbook
wb.save('Pharmacy_Calculator.xlsx')
print("Excel calculator created successfully: Pharmacy_Calculator.xlsx")
