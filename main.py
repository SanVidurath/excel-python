import decimal

import pymysql
from openpyxl import Workbook
from openpyxl.styles import Font
from numbers import Number

# Connect to MySQL database
connection = pymysql.connect(host='localhost',
                             user='root',
                             password='1234',
                             database='excel_python_auxilium')

# Create a new Excel workbook
wb = Workbook()
ws = wb.active

# Execute SQL query and fetch data
query_1 = "SELECT * FROM data"
query_2 = "SELECT column_name FROM INFORMATION_SCHEMA.COLUMNS WHERE table_name = 'data'"
cursor = connection.cursor()
cursor.execute(query_1)
data = cursor.fetchall()
cursor.execute(query_2)
column_names = cursor.fetchall()

# add column names
for i in range(1, len(column_names)+1):
        ws.cell(row=1, column=i, value=column_names[i-1][0])

# bold the headings
row_number = 1
for cell in ws[row_number]:
    cell.font = Font(bold=True)

# add other data
for row_index, row_data in enumerate(data, start=2):
    column_length = len(row_data)
    for col_index, cell_data in enumerate(row_data, start=1):
        ws.cell(row=row_index, column=col_index, value=cell_data)

# list to get the cell value if its numeric
col_name = []

# check if a cell is numeric or not
row_number = 2
for cell in ws[row_number]:
    if isinstance(cell.value, Number):
        col_name.append(cell.column)

# function to convert number to column index
def num_to_excel_column(n):
    """Converts a 1-based column number to its Excel column letter(s)."""
    result = ""
    while n > 0:
        # Adjust for 0-based remainder calculation
        n -= 1
        remainder = n % 26
        result = chr(65 + remainder) + result  # Add character and prepend
        n //= 26
    return result

max_rows = ws.max_row

for name in col_name:
    col_name_letter  = num_to_excel_column(name)
    ws[f'{col_name_letter}{max_rows+1}'] = f'=SUM({col_name_letter}2:{col_name_letter}{max_rows})'


wb.save('output.xlsx')

# Close the connection
connection.close()