import openpyxl

#Opening a workbook
wb=openpyxl.load_workbook("example3.xlsx") #wb object represents the excel file

print(wb.sheetnames) #Used to get the sheets in the workbook

sheet1=wb["Sheet1"] #Focusing on sheet1
print(sheet1)
print(sheet1.title)

active_sheet=wb.active #Gets the active sheet, Sheet presented when opened
print(active_sheet)

#Getting cells
print(sheet1["A1"]),
print(sheet1["A1"].value)  #well, shows the value at that cell

c=sheet1["B1"]
print(c.value)

print(f"Row {c.row}, Column {c.column}: {c.value}")  #Getting the row, col, and value
print(f"Cell {c.coordinate} is {c.value}")  #Can tap into the coordinates, well which is B1 here

#Can use row and col numbers instead of letters by using .cell(row=i, column=j) method
print(sheet1.cell(row=1, column=1).value)

for i in range(1,4):
    print(f"Row 1, Column {i}: {sheet1.cell(row=1, column=i).value}")

#Getting size of the sheet, highest row and col
print(sheet1.max_row)
print(sheet1.max_column)