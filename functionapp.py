import openpyxl as xl
from openpyxl.chart import BarChart, Reference

def process_workbook(filename):
    wb = xl.load_workbook(filename)
    sheet = wb['Sheet1'] #this means we are accessing sheet1 of our Excel file (transactions)
    #cell = sheet['A1']#here we are accessing the cell a1 from Excel sheet
    #cell = sheet.cell(1, 1)#another way to access the cee
    #print(cell.value)
    #print(sheet.max_row)#this prints the number of rows in the sheet

    #below we will access the values in the price column of the sheet and reduce price by 20%
    for row in range(2, sheet.max_row + 1):
        cell = sheet.cell(row, 3)
        corrected_price = cell.value * 0.8
        #creating a new column 4 to store corrected value prices
        corrected_price_cell = sheet.cell(row, 4)
        corrected_price_cell.value = corrected_price

    #creating a barchart from the values in column 4
    values = Reference(sheet,
              min_row=2,
              max_row=sheet.max_row,
              min_col=4,
              max_col=4)
    chart = BarChart()
    chart.add_data(values)
    sheet.add_chart(chart, 'E2') #adding the chart to the sheet in cell E2
    wb.save(filename)



