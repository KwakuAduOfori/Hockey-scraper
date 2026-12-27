import openpyxl,pprint
from openpyxl.utils import get_column_letter, column_index_from_string

# Opening a workbook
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

#Get column letter and index from string
print(get_column_letter(43)) #Col 43's letter representation
print(column_index_from_string("B")) #B's column number representation

print(sheet1["A1":"C3"]) #displays tuples of row elements, say all objects of col1, then 2, then 3...

for column_objects in sheet1["A1":"C3"]:
    for cell_object in column_objects:
        print(cell_object.value)
    print("_______________________")



# Using list on a rows or columns allows you to iterate through the cell objects within them

columns=list(sheet1.columns)
for column_object in columns:
    for cell_object in column_object:
        print(f" {cell_object.coordinate} {cell_object.value}")


wb=openpyxl.load_workbook('censuspopdata.xlsx')
sheet=wb['Population by Census Tract']
country_data={}

for i in range(2, sheet.max_row + 1): #Go through every row number, starts from 2, cause we don't want to include the headings
    state=sheet["B"+ str(i)].value  #Get the value at the particular coordinate
    county=sheet["C"+ str(i)].value
    population=sheet["D"+ str(i)].value

    # If there is nothing in the dictionary, or the state isn't in the dictionary, its value should be an empty dictionary
    country_data.setdefault(state,{})

    # Now go on to access the value of state which is the dictionary it now has.
    # Set another setdefault method such that if there is no particular county with that county name inside it,
    # define one, and return population and tracts, which all start from 0

    country_data[state].setdefault(county,{"population":0, "tracts":0})


    #Now update the tracts and population, because once it makes the key in the line above, it does not update it with new entries,
    #Once it sees that the key exists it doesn't bother doing anything else
    #So you get a situation where, you only get the values of the first iteration of the key, and that's all
    #So you have to manually update
    country_data[state][county]["tracts"]+=1
    country_data[state][county]["population"]+=int(population)




#Save census data to a .py file using pprint for a nice format
#Can import the file and access its data easily
with open("censusdata2010.py","w") as f:
    f.write("all_data="+pprint.pformat(country_data))


