import xlrd
from openpyxl import Workbook

xls_book = xlrd.open_workbook('template.xls', formatting_info=True)
xls_sheet = xls_book.sheet_by_index(0)

wb = Workbook()
ws = wb.active

for row in range(xls_sheet.nrows):
    for col in range(xls_sheet.ncols):
        cell_value = xls_sheet.cell_value(row, col)
        ws.cell(row=row+1, column=col+1, value=cell_value)

wb.save('template.xlsx')
print("Converted template.xls to template.xlsx successfully!")
