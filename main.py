import pymysql
from openpyxl import Workbook
from openpyxl.styles import Font
from numbers import Number

# function to get MySQL database connection
def get_db_connection(db_password):
    try:
        connection = pymysql.connect(host='localhost',
                             user='root',
                             password=f'{db_password}',
                             database='excel_python_auxilium')
        print('Connection successful')
        return connection
    except pymysql.connect.Error as error:
        print(f"Error: {error}")
        return None


# function to fetch column names from db and add them to worksheet
def fetch_column_names_and_add_to_db(connection, worksheet):
    query = "SELECT column_name FROM INFORMATION_SCHEMA.COLUMNS WHERE table_name = 'data'"
    cursor = connection.cursor()
    cursor.execute(query)
    column_names = cursor.fetchall()

    # add column names
    for i in range(1, len(column_names)+1):
            worksheet.cell(row=1, column=i, value=column_names[i-1][0])

    # bold the headings
    row_number = 1
    for cell in worksheet[row_number]:
        cell.font = Font(bold=True)

# function to fetch records from db and add to the worksheet
def fetch_records_and_add_to_db(connection, worksheet):
    query = "SELECT * FROM data"
    cursor = connection.cursor()
    cursor.execute(query)
    data = cursor.fetchall()

    # add records
    for row_index, row_data in enumerate(data, start=2):
        for col_index, cell_data in enumerate(row_data, start=1):
            worksheet.cell(row=row_index, column=col_index, value=cell_data)


# function to get all numeric columns
def get_all_numeric_columns(worksheet):
    col_names = []
    row_number = 2
    for cell in worksheet[row_number]:
        if isinstance(cell.value, Number):
            col_names.append(cell.column)

    return col_names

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

if __name__ == "__main__":
    db_connection = get_db_connection(input('Enter database password : '))
    if db_connection is None:
        print("Connection couldn't be made to the database. Try again later!")
    else:
        # create a new workbook
        wb = Workbook()
        ws =  wb.active

        # write data from db to excel
        fetch_column_names_and_add_to_db(db_connection, ws)
        fetch_records_and_add_to_db(db_connection, ws)

        # find out the numeric columns
        numeric_columns = get_all_numeric_columns(ws)


        max_rows = ws.max_row
        for name in numeric_columns:
            col_name_letter = num_to_excel_column(name)
            ws[f'{col_name_letter}{max_rows + 1}'] = f'=SUM({col_name_letter}2:{col_name_letter}{max_rows})'

        # write to the workbook
        wb.save('output.xlsx')

        # close db connection
        db_connection.close()

