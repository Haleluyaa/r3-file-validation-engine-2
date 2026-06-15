import pathlib
import json
import sys
from datetime import datetime
from dataclasses import dataclass, replace
import functools
import os
import re


def load_config(config_path="config/config.json"):
    try:
        with open(config_path, "r+") as f:
            config = json.load(f)
            # Use __file__ to get the absolute path to the project root and cast to string for JSON
            config['base_path'] = str(pathlib.Path(__file__).resolve().parent.parent)
            f.seek(0)
            json.dump(config, f, ensure_ascii=False, indent=4)
            f.truncate()
    except Exception as e:
        print(f"Error reading {config_path}:", e)
        sys.exit(1)
    return config

def gen_current_ddmmyyyyhhmmss():
    return datetime.now().strftime("%Y%m%d%H%M%S")

# Initialize global variable so it can be imported by ImportData.py and ExportExcel.py
global_config = load_config()
base_path = global_config.get("base_path", "")

@dataclass
class data_extract:
    """Class to store data extract following spec excel sheet."""
    name: str
    length: int
    position: list
    data_type: str
    decimal_point: int
    is_section: bool
    section: str
    Mandatory: bool
    allow_empty: bool
    min_value: int
    max_value: int
    pattern: str
    value: str
    is_decoding: bool
    encoding: str
    disable: bool

def readfile_dec(func):
    """Decorator that reads a file and processes each line with the decorated function.

    The outer call signature is: func(file_path, encoding, spec, **kwargs)
    The inner (decorated) function receives:  func(line, encoding, spec, **kwargs)
    and should return the extracted record for that line.
    """
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        if len(args) < 3:
            raise ValueError("readfile_dec requires at least file_path, encoding, and spec arguments")

        file_path = args[0]
        encoding  = args[1]
        spec      = args[2]

        print(f"Reading file: {file_path}")

        if not os.path.isabs(file_path):
            base_dir  = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            full_path = os.path.join(base_dir, file_path)
        else:
            full_path = file_path

        data = []
        with open(full_path, 'r', encoding=encoding, errors='ignore') as f:
            for line in f:
                line = line.strip()
                if line:
                    record = func(line, spec, **kwargs)
                    print(f"function name: {func.__name__}")
                    data.append(record)
        return data
    return wrapper

def extract_data(file_path, encoding, spec, eliminator=''):
    """Dispatch to the correct extractor based on whether an eliminator is provided.
       Args:
       file_path (str): path to the file to extract data from
       encoding (str): encoding of the file
       spec (list): list of data_extract
       eliminator (str): eliminator of the file
       Returns:
       list of data_extract with value populated
    """
    if eliminator != '' and eliminator != 'None':
        print("Extract data by eliminator")
        return extract_data_by_eliminator(file_path, encoding, spec, eliminator=eliminator)
        ### first step call readfile_dec wrapper func ###
    else:
        return extract_data_by_position(file_path, encoding, spec)
        ### first step call readfile_dec wrapper func ###

def validate_extract_data(extract_data):
    """
    Validate each data_extract field in pure Python and return a list of list of status dicts.
    Each status dict: {field, value, result ('PASS'|'FAIL'), fail_message (list of reasons), section}

    Args:
        extract_data: list[list[data_extract]] — output of extract_data()
    Returns:
        list[list[dict]]
    """
    ws_pattern = '[\\s*]'
    results = []

    for line_data in extract_data:
        record = []
        for field in line_data:
            fail_reasons = []

            # Validate Decimal Point — skip when decimal_point is 0 (N/A)
            if field.decimal_point != 0 and field.pattern:
                if not re.search(field.pattern, field.value):
                    fail_reasons.append('Decimal Point')

            # Validate Min — value must be > min_value
            if field.min_value is not None and field.value.strip() != '':
                try:
                    if not (float(field.value) > float(field.min_value)):
                        fail_reasons.append('Min')
                except (ValueError, TypeError):
                    pass

            # Validate Max — value must be < max_value
            if field.max_value is not None and field.value.strip() != '':
                try:
                    if not (float(field.value) < float(field.max_value)):
                        fail_reasons.append('Max')
                except (ValueError, TypeError):
                    pass

            # Validate Mandatory — field.Mandatory=True means value must not be empty
            if field.Mandatory and (field.value is None or field.value == ''):
                fail_reasons.append('Mandatory')

            # Validate Allow Null — field.allow_empty=False means value must not be empty
            if not field.allow_empty and (field.value is None or field.value == ''):
                fail_reasons.append('Allow Null')

            # Validate Pattern — use raw value for whitespace pattern, stripped otherwise
            if field.pattern:
                print(f"field value : {field.value}")
                if is_empty_or_whitespace(field.value) :
                    if field.Mandatory and not field.allow_empty:
                        fail_reasons.append("Mandatory (Cannot be empty or None)")
                else:
                    check_value = field.value if field.pattern == ws_pattern else field.value.strip()
                    if not re.search(field.pattern, check_value):
                        fail_reasons.append(f"Pattern is missing : {field.pattern}")

            record.append({
                'field': field.name,
                'value': field.value,
                'result': 'FAIL' if fail_reasons else 'PASS',
                'fail_message': fail_reasons,
                'section': field.section,
            })
        results.append(record)
    return results

@readfile_dec
def extract_data_by_position(line, spec, **kwargs):
    """
    Extract values from a fixed-width txt line using the spec (list of data_extract).
    - Mixed sections (spec has both 'H' and 'D'): filter entries by line[0] matching entry.section
    - Single section (spec has only 'D' or only 'H'): extract all entries without filtering
    Returns a list of data_extract copies with value populated.
    """
    sections_in_spec = set(entry.section for entry in spec if entry.section)
    has_multiple_sections = len(sections_in_spec) > 1
    current_section = line[0] if line else ''

    result = []
    for entry in spec:
        if has_multiple_sections and entry.is_section and entry.section != current_section:
            continue
        start = entry.position[0] - 1   # convert 1-based start to 0-based index
        end   = entry.position[1]       # inclusive end → Python slice exclusive end needs no -1
        value = line[start:end] if line else ''
        result.append(replace(entry, value=value))
    return result

@readfile_dec
def extract_data_by_eliminator(line, spec, **kwargs):
    """
    Extract values from a delimited txt line using the spec (list of data_extract).
    - is_section=True  : value = first character of the line (to be matched against section field)
    - is_section=False : value = token at the field's positional index after splitting by eliminator
    Returns a list of data_extract copies with value populated.
    """
    eliminator = kwargs.get('eliminator', '')
    tokens = line.split(eliminator)
    print(f"tokens : {tokens}")
    print(f"len of spec : {len(spec)}")
    spec_clearify = [item for item in spec if not item.disable]
    result = []
    for i, entry in enumerate(spec_clearify):
        result.append(replace(entry, value=tokens[i]))
    return result

def is_empty_or_whitespace(text:str):
    if not text or not text.strip() or text == None:
        return True
    return False

