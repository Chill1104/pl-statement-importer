#!/usr/bin/env python
# coding: utf-8

# In[2]:


# ==================== IMPORT FINANCIAL DATA ====================
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from datetime import date
from zipfile import BadZipFile
import re

folder = Path(input("Get data from :").strip())
targetFile = Path(input("Put data to :").strip())

if folder.is_dir():
    excelFile = [f for f in folder.rglob("*")
             if f.is_file()
             and f.suffix.lower() == ".xlsx"
             and not f.name.startswith("~$")
             and f.resolve() != targetFile.resolve()]
else:
    raise FileNotFoundError(f"Could not find the source folder: {folder}")

if not excelFile:
    raise FileNotFoundError(f"No source .xlsx files found in: {folder}")

if targetFile.is_file():
    workbook = load_workbook(targetFile)
else:
    raise FileNotFoundError(f"Could not find the target template: {targetFile}")

sheetName = input("This is data of company :").strip()

if sheetName not in workbook.sheetnames:
    raise ValueError(f"Company sheet '{sheetName}' was not found.")
else:

    # ==================== PROCESS SOURCE FILES ====================
    targetSheet = workbook[sheetName]

    # ==================== REPORT MONTHS ====================
    monthNames = {
        3: ("มีนาคม", "มี.ค.", "march"),
        6: ("มิถุนายน", "มิ.ย.", "june"),
        9: ("กันยายน", "ก.ย.", "september"),
        12: ("ธันวาคม", "ธ.ค.", "december")
    }

    for f in excelFile:

        try:
            source = load_workbook(f, data_only=True)
        except (BadZipFile, OSError, KeyError, ValueError) as error:
            print(f"Could not open {f.name}: {error}")
            continue

        # ==================== FIND P&L SHEET ====================
        PandLsheet = None
        dataCol = None

        for sheet in source.worksheets:

            rows = list(sheet.iter_rows(
                max_row=10,
                max_col=29,
                values_only=True
            ))

            header = " ".join(
                str(v)
                for line in rows
                for v in line
                if isinstance(v, str)
            )

            header = (sheet.title + " " + header).lower().replace("ํา", "ำ")

            title = "".join(header.split())

            if "งบกำไรขาดทุน" not in title:
                continue

            if ("หกเดือน" in title or "เก้าเดือน" in title) and "สามเดือน" not in title:
                continue

            if not sheet.title.strip().upper().startswith("OCI"):
                PandLsheet = sheet
                break

        if PandLsheet is None:
            print(f"No P&L tab found in {f}")
            source.close()
            continue

        # ==================== IDENTIFY FINANCIAL UNIT ====================
        unit = 1

        if "พันบาท" in header:
            unit = 1000

        elif "ล้านบาท" in header:
            unit = 1000000

        # ==================== READ MONTH AND YEAR ====================
        months = set()
        years = set()
        yearCols = {}

        for line in rows:
            for col, value in enumerate(line, 1):

                if value is None:
                    continue

                text = str(value).lower().strip()

                named = {
                    m for m, names in monthNames.items()
                    if any(name in text for name in names)
                }

                months.update(named)

                if isinstance(value, date):
                    months.add(value.month)
                    found = [value.year]

                elif named or re.fullmatch(
                    r"(?:พ\.?ศ\.?\s*)?\d{4}(?:\.0)?", text
                ):
                    found = re.findall(
                        r"(?<!\d)(?:20\d\d|25\d\d)(?!\d)",
                        text
                    )

                else:
                    continue

                cellYears = set()

                for token in found:
                    y = int(token)

                    if y >= 2500:
                        y -= 543

                    cellYears.add(y)

                years.update(cellYears)

                if len(cellYears) == 1 and col > 2:
                    yearCols.setdefault(col, set()).update(cellYears)

        if len(months) != 1 or not years:
            print(f"Check reporting date in {f}: months {months}, years {years}")
            source.close()
            continue

        year = max(years)
        month = next(iter(months))

        compact = "".join(header.split())

        three = any(t in compact for t in (
            "สามเดือน",
            "3เดือน",
            "threemonths",
            "3months",
            "ไตรมาส"
        ))

        annual = any(t in compact for t in (
            "สำหรับปี",
            "สิบสองเดือน",
            "12เดือน",
            "yearended",
            "annual"
        ))

        cumulative = any(t in compact for t in (
            "หกเดือน",
            "เก้าเดือน",
            "6เดือน",
            "9เดือน",
            "sixmonths",
            "ninemonths"
        ))

        # ==================== QUARTER OR YEARLY ====================
        if month == 12 and annual and not three:
            quarter = 5

        elif month in monthNames and not annual and (
            three or (month != 12 and not cumulative)
        ):
            quarter = month // 3

        else:
            print(f"Check reporting period in {f}")
            source.close()
            continue

        targetRow = year - 2009

        if targetRow < 1 or targetSheet.cell(1, targetRow).value != year:
            print(f"Year {year} is missing from the template.")
            source.close()
            continue

        allDataCol = [
            col for col, values in yearCols.items()
            if values == {year}
        ]

        # ==================== SELECT CONSOLIDATED DATA ====================
        if "งบการเงินรวม" in compact:

            allDataCol = [
                col for col in allDataCol
                if any(
                    "".join(str(line[col - 1]).split()) == "งบการเงินรวม"
                    for line in rows
                )
            ]

        if not allDataCol:
            print(f"No data column found for {year} in {f}")
            source.close()
            continue

        # ==================== SELECT DATA COLUMN ====================
        if len(allDataCol) > 2:
            print(f"Multiple data columns found in Q{quarter}/{year}")
            source.close()
            continue

        elif len(allDataCol) > 1:

            for row in range(1, 20):
                label = PandLsheet.cell(row, 1).value

                if not isinstance(label, str) or "รายได้" not in label:
                    label = PandLsheet.cell(row, 2).value

                if not isinstance(label, str):
                    continue

                if "รายได้" not in label or "ขาย" not in label:
                    continue

                value0 = PandLsheet.cell(row, allDataCol[0]).value
                value1 = PandLsheet.cell(row, allDataCol[1]).value

                if type(value0) not in (int, float):
                    continue

                if type(value1) not in (int, float):
                    continue

                if value0 > value1:
                    dataCol = allDataCol[1]

                elif value1 > value0:
                    dataCol = allDataCol[0]

                else:
                    continue

                break

        else:
            dataCol = allDataCol[0]

        if dataCol is None:
            print(f"Cannot determine data column in Q{quarter}/{year}")
            source.close()
            continue

        # ==================== FIND FINANCIAL ITEMS ====================
        foundRows = set()

        itemCols = [
            (PandLsheet, col)
            for col in range(1, 5)
        ]

        # ==================== FIND SEPARATE OCI SHEET ====================
        if "ซาบีน่า" in compact:

            period = "".join(
                str(v)
                for v in rows[3]
                if v is not None
            )

            for sheet in source.worksheets:

                if not sheet.title.strip().upper().startswith("OCI"):
                    continue

                other = list(sheet.iter_rows(
                    max_row=10,
                    max_col=29,
                    values_only=True
                ))

                otherPeriod = "".join(
                    str(v)
                    for v in other[3]
                    if v is not None
                )

                if "".join(otherPeriod.split()) == "".join(period.split()):

                    itemCols.extend(
                        (sheet, col)
                        for col in range(1, 5)
                    )

                    break

        for itemSheet, col in itemCols:
            for row in range(1, 41):

                cell = itemSheet.cell(row, col).value

                if not isinstance(cell, str):
                    continue

                label = "".join(cell.split()).replace("ํา", "ำ")

                # ==================== MATCH P&L ITEMS ====================
                if itemSheet is not PandLsheet:

                    if "เบ็ดเสร็จอื่นสำหรับ" in label:
                        headerRow = 108

                    elif "เบ็ดเสร็จรวมสำหรับ" in label:
                        headerRow = 116

                    else:
                        continue

                elif "ซาบีน่า" in compact and label == "รายได้จากการบริการ":
                    continue

                elif label == "ต้นทุนในการจัดจำหน่าย":
                    headerRow = 44

                elif label == "รายได้(ค่าใช้จ่าย)ภาษีเงินได้":
                    headerRow = 92

                elif label in (
                    "กำไร(ขาดทุน)สำหรับงวด",
                    "กำไร(ขาดทุน)สำหรับปี"
                ):
                    headerRow = 100

                elif label in (
                    "ส่วนที่เป็นของบริษัทใหญ่",
                    "ส่วนที่เป็นของผู้ถือหุ้นบริษัทใหญ่"
                ) and targetSheet["A124"].value == "Net Profit attributable to shareholders":
                    headerRow = 124

                elif "รายได้" in label and ("ขาย" in label or "บริการ" in label):
                    headerRow = 3

                elif label.startswith("ต้นทุน") and ("ขาย" in label or "บริการ" in label):
                    headerRow = 36

                elif "กำไร" in label and "ขั้นต้น" in label:
                    headerRow = 27

                elif "รายได้อื่น" in label:
                    headerRow = 11

                elif "รวมรายได้" in label or "รายได้รวม" in label:
                    headerRow = 19

                elif "รวมค่าใช้จ่าย" in label or "ค่าใช้จ่ายรวม" in label:
                    headerRow = 60

                elif "ค่าใช้จ่าย" in label and ("ขาย" in label or "จำหน่าย" in label):
                    headerRow = 44

                elif "ค่าใช้จ่าย" in label and "บริหาร" in label:
                    headerRow = 52

                elif "กำไร" in label and (
                    "ดำเนินงาน" in label or
                    ("ภาษี" in label and "ต้นทุนทางการเงิน" in label)
                ):
                    headerRow = 68

                elif "ต้นทุนทางการเงิน" in label and "กำไร" not in label:
                    headerRow = 76

                elif "เบ็ดเสร็จ" in label and "อื่น" in label:
                    headerRow = 108

                elif "เบ็ดเสร็จ" in label and "รวม" in label:
                    headerRow = 116

                elif "กำไร" in label and "ภาษี" in label:
                    headerRow = 84

                elif label in (
                    "ภาษีเงินได้",
                    "ค่าใช้จ่ายภาษีเงินได้"
                ):
                    headerRow = 92

                elif label in (
                    "กำไรสุทธิ",
                    "กำไรสุทธิสำหรับงวด",
                    "กำไรสำหรับรอบระยะเวลา",
                    "กำไรสุทธิสำหรับรอบระยะเวลา",
                    "กำไรสุทธิสำหรับปี"
                ):
                    headerRow = 100

                elif "กำไรต่อหุ้นขั้นพื้นฐาน" in label and targetSheet["A124"].value == "EPS":
                    headerRow = 124

                else:
                    continue

                if headerRow in foundRows:
                    print(f"Duplicate item: {label} in {f.parent.name}")
                    continue

                # ==================== READ AND WRITE FINANCIAL AMOUNTS ====================
                value = itemSheet.cell(row, dataCol).value

                if isinstance(value, str):
                    text = value.strip().replace(",", "")

                    if text.startswith("(") and text.endswith(")"):
                        text = "-" + text[1:-1].strip()

                    try:
                        amount = float(text)
                    except ValueError:
                        continue

                elif type(value) in (int, float):
                    amount = value

                else:
                    continue

                targetCell = targetSheet.cell(headerRow + quarter, targetRow)

                if headerRow != 124 or targetSheet["A124"].value != "EPS":
                    amount *= unit

                if targetCell.value is not None:

                    if targetCell.value != amount:
                        print(f"Conflicting data: {label} in {f.parent.name}")

                    continue

                targetCell.value = amount
                foundRows.add(headerRow)

        source.close()

    # ==================== CALCULATE Q4 ====================
    yearCols = [
        cell.column for cell in targetSheet[1]
        if type(cell.value) is int
    ]

    quarterCol = max(yearCols) + 2

    for row in range(2, targetSheet.max_row + 1):

        if targetSheet.cell(row, quarterCol).value != "Q1":
            continue

        if row == 125 and targetSheet["A124"].value == "EPS":
            continue

        for col in reversed(yearCols):

            q1 = targetSheet.cell(row, col)
            q2 = targetSheet.cell(row + 1, col)
            q3 = targetSheet.cell(row + 2, col)
            q4 = targetSheet.cell(row + 3, col)
            yearly = targetSheet.cell(row + 4, col)

            if q4.value is not None:
                continue

            if all(type(cell.value) in (int, float) for cell in (q1, q2, q3, yearly)):

                q4.value = (
                    f"={yearly.coordinate} - {q1.coordinate}"
                    f" - {q2.coordinate} - {q3.coordinate}"
                )

    # ==================== COMMON SIZE AND YOY GROWTH ====================
    columns = {
        targetSheet.cell(1, col).value: col
        for col in yearCols
    }

    for row in range(2, targetSheet.max_row + 1):

        if targetSheet.cell(row, quarterCol).value != "Yearly":
            continue

        for year, col in columns.items():

            current = targetSheet.cell(row, col).coordinate
            sales = targetSheet.cell(8, col).coordinate

            commonSize = targetSheet.cell(row + 1, col)
            yoyGrowth = targetSheet.cell(row + 2, col)

            commonSize.number_format = "0.00%"
            yoyGrowth.number_format = "0.00%"

            # ==================== CALCULATE COMMON SIZE ====================
            if (
                targetSheet.cell(row - 5, 1).value != "EPS"
                and commonSize.value is None
            ):

                commonSize.value = (
                    f'=IF(AND(ISNUMBER({current}),ISNUMBER({sales}),'
                    f'{sales}<>0),{current}/{sales},"")'
                )

            # ==================== CALCULATE YOY GROWTH ====================
            if year - 1 in columns and yoyGrowth.value is None:

                previous = targetSheet.cell(
                    row, columns[year - 1]
                ).coordinate

                yoyGrowth.value = (
                    f'=IF(AND(ISNUMBER({current}),ISNUMBER({previous}),'
                    f'{previous}<>0),({current}-{previous})/{previous},"")'
                )

    # ==================== SAVE AND CLOSE ====================
    workbook.save(targetFile)
    workbook.close()

    print("finish")


# In[ ]:




