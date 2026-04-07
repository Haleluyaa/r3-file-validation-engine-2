import openpyxl
import warnings
import os
from lib.common import base_path

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

def load_excel_input(get_sheet_name, file_name):
    file_input = os.path.normpath(os.path.join(base_path, file_name))
    # print(file_input)
    excel_file = openpyxl.load_workbook(file_input, data_only = True)
    sheet_name = get_sheet_name # sheet name on excel file
    environment_sheet = excel_file[sheet_name]
    column_name = [] # gether row of column name
    for col in range(1, environment_sheet.max_column + 1):
        column_name.append(environment_sheet.cell(row=1, column=col).value)
    data = []
    for row in range(2, environment_sheet.max_row + 1):
        elm = {}
        for col in range(1, environment_sheet.max_column + 1):
            elm[column_name[col - 1]] = environment_sheet.cell(row = row, column = col).value
        data.append(elm)
    print (data)
    return data
    