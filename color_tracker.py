import openpyxl
from openpyxl.styles import PatternFill

wb = openpyxl.load_workbook("data.xlsx")
ws=wb.active

green = PatternFill(start_color="C6EFCE",end_color="C6EFCE",fill_type="solid")
yellow=PatternFill(start_color="FFEB9C",end_color="FFEB9C",fill_type="solid")
red = PatternFill(start_color="FFC7CE",end_color="FFC7CE",fill_type="solid")

for row in ws.iter_rows(min_row=2,max_row=ws.max_row):
    status=row[6].value #column 7=status
    color=None
    if status == "Done":
        color=green
    elif status == "In progress":
        color = yellow
    elif status == "Not Started":
        color-red

    if color:
        for cell in row:
            cell.fill =color

wb.save("data.xlsx")
print("Colored!Open data.xlsx in Excel to see it")                        