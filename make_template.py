#!/usr/bin/env python
# coding: utf-8

# In[28]:


# ==================== MAKE TEMPLATE ====================
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Side, Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule

line = Side(style = "thin", color = "000000")
allBorder = Border(left = line, right = line, top = line, bottom = line)
sideBorder = Border(left = line, right = line)

targetFile = Path(input("Make template in :").strip())
if targetFile.exists():
    workbook = load_workbook(targetFile)
else:
    workbook = Workbook()
    workbook.remove(workbook.active)
    print("Could not find")

sheetName = input("Company name is :")

# ==================== CREATE NEW COMPANY ====================
if sheetName not in workbook.sheetnames:

    inputYear = input("This year is (C.E.):").strip()
    while not inputYear.isdecimal() or not 2010 <= int(inputYear) <= 2568:
        inputYear = input("Unvalid year, try again : ").strip()
    year = int(inputYear)

    firstCol = 1
    lastCol = year - 2009
    quarterCol = lastCol + 2

    sheet = workbook.create_sheet(title = sheetName)
    sheet.freeze_panes = "A2"

    for y in range(2010, year + 1):
        cell = sheet.cell(1, y - 2009)
        cell.value = y
        cell.font = Font(bold = True)
        cell.border = allBorder
        sheet.column_dimensions[cell.column_letter].width = 13

    sheet.column_dimensions[get_column_letter(quarterCol)].width = 22
    sheet.column_dimensions[get_column_letter(quarterCol - 1)].width = 13

    # ==================== CREATE P&L LAYOUT ====================
    currRow = 2
    sheet = workbook[sheetName]
    for header, color in [
    ("Revenue", "FF0070C0"),
    ("Sales Revenue", "FF00B0F0"),
    ("Other Income", "FF00B0F0"),
    ("Total Revenue", "FF0070C0"),
    ("Gross Profit", "FF00B050"),
    ("Expenses", "FFFF0000"),
    ("Cost of Sales", "FFFFC000"),
    ("Selling Expenses", "FFFFC000"),
    ("Administrative Expenses", "FFFFC000"),
    ("Total Expenses", "FFFF0000"),
    ("EBIT", "FF00B050"),
    ("Finance Costs", "FFFFC000"),
    ("EBT", "FF00B050"),
    ("Income Tax", "FFFFC000"),
    ("Net Profit", "FF00B050"),
    ("Other Comprehensive Income", "FF00B0F0"),
    ("Total Comprehensive Income", "FF00B050"),
    ("EPS", "FF00B050")
    ]:

        heading = sheet[f"A{currRow}"]
        heading.value = header
        heading.alignment = Alignment(horizontal = "center")
        heading.fill = PatternFill(fill_type="solid", fgColor = color)
        heading.font = Font(bold = True, color = "FFFFFFFF")
        heading.border = allBorder

        sheet.merge_cells(
            start_row = currRow, start_column = 1,
            end_row = currRow, end_column = lastCol,
        )
        currRow += 1

        if header == "Revenue" or header == "Expenses":
            continue

        labels = ["Q1", "Q2", "Q3", "Q4", "Yearly", "%Common Size", "%YOY Growth"]

        for i in range(7):
            for col in range(1, lastCol + 1):
                sheet.cell(currRow, col).font = Font(bold = True)
                if i < 4:
                    sheet.cell(currRow, col).border = sideBorder

                else:
                    sheet.cell(currRow, col).border = allBorder

            labelCell = sheet.cell(currRow, quarterCol)
            labelCell.value = labels[i]
            labelCell.font = Font(bold = True)
            labelCell.alignment = Alignment("left")
            currRow += 1

# ==================== EXTEND AN EXISTING COMPANY SHEET ====================
else:
    inputLastYear = input("Want to add to year (C.E.):")
    while not inputLastYear.isdecimal() or not 2010 <= int(inputLastYear) <= 2568:
        inputLastYear = input("Unvalid year, try again:").strip()

    lastYear = int(inputLastYear)
    sheet = workbook[sheetName]

    currentYear = max(c.value for c in sheet[1] if type(c.value) is int)
    lastYear = max(currentYear, lastYear)
    firstCol = currentYear - 2009 + 1
    lastCol = lastYear - 2009
    quarterCol = lastCol + 2

    for y in range(currentYear + 1, lastYear + 1):
        sheet.column_dimensions[get_column_letter(y - 2009)].width = 13
        sheet.insert_cols(y - 2009)
        sheet.cell(1, y - 2009, y)
        sheet.cell(1, y - 2009).font = Font(bold = True)
        sheet.cell(1, y - 2009).border = allBorder
        currRow = 2

        for i in range(1, 19):
            col = y - 2009
            sheet.unmerge_cells(
                start_row = currRow, start_column = 1,
                end_row = currRow, end_column = col - 1
            )
            sheet.merge_cells(
                start_row = currRow, start_column = 1,
                end_row = currRow, end_column = col
            )
            currRow += 1
            if i == 1 or i == 6:
                continue
            for j in range(7):
                sheet.cell(currRow, y - 2009).font = Font(bold = True)
                if j < 4:
                    sheet.cell(currRow, y - 2009).border = sideBorder
                else:
                    sheet.cell(currRow, y - 2009).border = allBorder
                currRow += 1

    sheet.column_dimensions[get_column_letter(quarterCol - 1)].width = 13
    sheet.column_dimensions[get_column_letter(quarterCol)].width = 22

# ==================== NUMBER AND COLOR FORMATTING ====================
sheet.cell(1, quarterCol).value = "หน่วย: ล้านบาท"

lastLetter = get_column_letter(lastCol)

for row in range(2, sheet.max_row + 1):
    if sheet.cell(row, quarterCol).value != "Q1":
        continue

    for col in range(firstCol, lastCol + 1):
        for i in range(5):
             if row == 125:
                sheet.cell(row + i, col).number_format = '#,##0.000'
             else:
                sheet.cell(row + i, col).number_format = '#,##0.000,,'

    if lastCol < 2:
        continue
    cells = f"B{row}:{lastLetter}{row + 4}"

    formula = f"AND(ISNUMBER(B{row}), ISNUMBER(A{row}), B{row} > A{row})"
    greenRule = FormulaRule(formula = [formula], font = Font(color = "FF008000"))
    sheet.conditional_formatting.add(cells, greenRule)

    formula = f"AND(ISNUMBER(B{row}), ISNUMBER(A{row}), B{row} < A{row})"
    redRule = FormulaRule(formula = [formula], font = Font(color = "FFFF0000"))
    sheet.conditional_formatting.add(cells, redRule)

# ==================== SAVE AND CLOSE ====================
print("finish")
workbook.save(targetFile)
workbook.close()

