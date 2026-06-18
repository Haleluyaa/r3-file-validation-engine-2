import openpyxl
import warnings
import os
from lib.common import base_path, data_extract, global_config

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

def load_excel_input(get_sheet_name, file_name):
    """Load data from excel to \[{'S No': 1,
        'Field': 'WS-I-DATA-TYPE',
        'Start Position': 1,
        'Length': 1,
        'Type': 'alphabetic_en',
        'Decimal Point': 'N/A',
        'Section': 'H',
        'Min': 'N/A',
        'Max': 'N/A',
        'Mandatory': 'Y',
        'Allow Null': 'N',
        'Duplicates': None,
        'Data Dependencies': None,
        'Data Consistency': None,\},...] 
    """
    # print(f"base_path: {base_path}")
    file_input = os.path.normpath(os.path.join(base_path, file_name))
    # print(f"file_input: {file_input}")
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

def build_data_structure(sheet_name, file_name):
    """
    Create init data structure following dataClass of data_extract using excel file and 
    job_config from config.json. then return list of data(entry) form.
    """
    # print(f"filename : {file_name}")
    spec_data = load_excel_input(sheet_name, file_name)
    type_data = load_excel_input("Type", file_name)
    result = []
    
    # Create mapping from Excel type to Pattern
    pattern_mapping = {item['Excel']: item['Pattern'] for item in type_data if item.get('Excel') is not None}
    
    current_job = os.environ.get("CURRENT_JOB")
    job_config = global_config.get("Job_configured", {}).get(current_job, {})
    is_decoding_config = job_config.get("is_decoding", False)
    encoding_config = job_config.get("encoding", "utf-8")
    
    for row in spec_data:
        start = int(float(row['Start Position'])) if row['Start Position'] not in (None, 'N/A') else 0
        length = int(float(row['Length'])) if row['Length'] not in (None, 'N/A') else 0
        decimal_point = int(row['Decimal Point']) if row['Decimal Point'] not in (None, 'N/A') else 0
        min_value = row['Min'] if row['Min'] not in (None, 'N/A') else None
        max_value = row['Max'] if row['Max'] not in (None, 'N/A') else None
        section = row['Section'] if row['Section'] not in (None, 'N/A') else None
        is_decoding = is_decoding_config
        encoding = encoding_config
        entry = data_extract(
            name=str(row['Field']) if row['Field'] is not None else '',
            length=length,
            position=[start, start + length - 1],
            data_type=str(row['Type']) if row['Type'] is not None else '',
            decimal_point=decimal_point,
            is_section=True if row['Section'] is not None else False,
            section=section,
            Mandatory=row['Mandatory'] == 'Y',
            allow_empty=row['Allow Null'] == 'Y',
            min_value=min_value,
            max_value=max_value,
            # Map pattern from type_data
            pattern=str(pattern_mapping.get(row['Type'], '')) if pattern_mapping.get(row['Type']) is not None else '',
            value='',
            is_decoding=bool(is_decoding),
            encoding=encoding,
            disable = True if row['Field'].lower() == "filler" and row['Type'].lower() == 'delimiter' else False
        )
        result.append(entry)
    return result
    