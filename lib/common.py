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
            if not field.allow_empty and is_empty_or_whitespace(field.value):
                fail_reasons.append('Not allow null')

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

def extract_data_by_eliminator(file_path, encoding, spec, eliminator=''):
    """
    Extract values from a delimited txt file, section-aware.

    When the spec has multiple sections, txt lines are mapped by file position:
      - Section H  →  first line  (header row)
      - Section D  →  middle lines  (data rows, everything between first and last)
      - Section F (or any other non-H / non-D section)  →  last line  (footer row)

    For single-section specs every line is validated against that one section.

    '"|"' placeholder entries and FILLER entries are excluded from token mapping
    because they mark delimiter/structural positions, not real data columns.

    Records are grouped by section (H first, D middle, F last) so prepare_table
    produces one clean sub-table per section followed by a single combined total.
    """
    if not os.path.isabs(file_path):
        base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        full_path = os.path.join(base_dir, file_path)
    else:
        full_path = file_path

    print(f"Reading file: {file_path}")

    with open(full_path, 'r', encoding=encoding, errors='ignore') as f:
        lines = [line.strip() for line in f if line.strip()]

    if not lines:
        return []

    def build_entries(section):
        return [item for item in spec
                if not item.disable
                and (section is None or item.section == section)]
                # and str(item.name).strip() != '"|"'
                # and str(item.name).lower() != 'filler']

    def extract_line(line, entries):
        tokens = line.split(eliminator)
        print(f"tokens : {tokens}")
        print(f"len of spec : {len(entries)}")
        return [replace(e, value=tokens[i] if i < len(tokens) else '')
                for i, e in enumerate(entries)]

    sections_in_spec = set(entry.section for entry in spec if entry.section)

    # Single-section: all lines use the same entries
    if len(sections_in_spec) <= 1:
        entries = build_entries(next(iter(sections_in_spec), None))
        return [extract_line(line, entries) for line in lines]

    # Multi-section: assign lines by position in file
    h_entries = build_entries('H') if 'H' in sections_in_spec else []
    d_entries = build_entries('D') if 'D' in sections_in_spec else []
    other = [s for s in sections_in_spec if s not in ('H', 'D')]
    f_section = other[0] if other else None
    f_entries = build_entries(f_section) if f_section else []

    remaining = list(lines)
    h_lines = [remaining.pop(0)] if h_entries and remaining else []
    f_lines = [remaining.pop(-1)] if f_entries and remaining else []
    d_lines = remaining  # everything between first and last

    data = []
    for line in h_lines:
        data.append(extract_line(line, h_entries))
    for line in d_lines:
        data.append(extract_line(line, d_entries))
    for line in f_lines:
        data.append(extract_line(line, f_entries))
    return data

def is_empty_or_whitespace(text:str):
    if not text or not text.strip() or text == None:
        print(text)
        return True
    return False

