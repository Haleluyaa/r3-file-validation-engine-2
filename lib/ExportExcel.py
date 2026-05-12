from xlsxwriter import Workbook as wb
from datetime import datetime
from lib.common import base_path
import os


def prepare_table(results):
    """
    Convert raw validation results into a table ready for export_excel.

    Args:
        results: list[list[dict]] — output of validate_extract_data().
                 Each dict: {field, value, result, fail_message (list), section}
    Returns:
        list of rows consumable by export_excel()
    """
    table = []
    last_sig = None
    count_fail = 0
    count_pass = 0

    for record in results:
        if not record:
            continue

        sig = [item['field'] for item in record]
        sig_str = '|,'.join(sig)

        if last_sig != sig_str:
            if last_sig is not None:
                table.append([])           # blank separator between sections
            table.append(sig + ['Result', 'Fail Message'])
            last_sig = sig_str

        row = []
        row_result = 'PASS'
        col_message = []

        for item in record:
            row.append({'value': item['value'], 'result': item['result']})
            if item['result'] == 'FAIL':
                row_result = 'FAIL'
                reasons = ', '.join(item['fail_message'])
                col_message.append(f"{item['field']}: {reasons}")

        if record[0].get('section', '') != 'H':
            if row_result == 'FAIL':
                count_fail += 1
            else:
                count_pass += 1

        row.append(row_result)
        row.append(col_message)
        table.append(row)

    table.append(['Total', 'FAILED', count_fail])
    table.append(['Total', 'PASSED', count_pass])
    return table

def export_excel(data_test, file_name):
    print(f"data_test is {data_test}")
    output_path = os.path.normpath(os.path.join(base_path, 'output'))
    workbook = wb(os.path.join(output_path, f"{file_name}"))
    worksheet = workbook.add_worksheet("Summary")

    header_format = workbook.add_format({'bold': True, 'font_color': 'white', 'border': 1, 'bg_color': '#0070C0', 'font_size': 8})
    row_format = workbook.add_format({'bold': False, 'font_color': 'black', 'border': 1, 'font_size': 8})
    fail_cell_format = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#FF0000', 'border': 1, 'font_size': 8})
    pass_cell_format = workbook.add_format({'bold': True, 'font_color': 'green', 'border': 1, 'font_size': 8})
    result_fail_format = workbook.add_format({'bold': True, 'font_color': 'white', 'bg_color': '#FF0000', 'border': 1, 'font_size': 8})
    result_pass_format = workbook.add_format({'bold': True, 'font_color': 'green', 'border': 1, 'border_color': 'black','font_size': 8})
    total_label_format = workbook.add_format({'bold': True, 'font_color': 'white','bg_color': '#090909', 'border': 1, 'font_size': 8})
    total_fail_format = workbook.add_format({'bold': True, 'font_color': 'black', 'border': 1, 'font_size': 8})
    total_pass_format = workbook.add_format({'bold': True, 'font_color': 'black', 'border': 1, 'font_size': 8})
    
    for row_index, row_data in enumerate(data_test):
        if not row_data:
            continue
        is_header = isinstance(row_data[-1], str) and row_data[-1].strip().lower() == 'fail message'

        is_total_row = (
            isinstance(row_data[0], str) and row_data[0].strip().lower() in ['total', '']
            and len(row_data) >= 3
        )

        for col_index, cell in enumerate(row_data):
            if is_header:
                fmt = header_format
            elif is_total_row:
                if col_index == 0:
                    fmt = total_label_format
                elif isinstance(cell, str) and cell.strip().upper() == 'FAILED':
                    fmt = total_fail_format
                elif isinstance(cell, str) and cell.strip().upper() == 'PASSED':
                    fmt = total_pass_format
                else:
                    fmt = row_format
            else:
                if col_index == len(row_data) - 2:
                    fmt = result_fail_format if str(cell).strip().upper() == 'FAIL' else result_pass_format
                elif isinstance(cell, dict):
                    result = str(cell.get('result', '')).strip().upper()
                    value = cell.get('value', '')
                    fmt = fail_cell_format if result == 'FAIL' else row_format
                    cell = value
                else:
                    fmt = row_format
            if isinstance(cell, list):
                cell = ", ".join(map(str, cell))
            
            worksheet.write(row_index, col_index, cell, fmt)

    workbook.close()



    