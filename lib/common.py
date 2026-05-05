import pathlib
import json
import sys
from datetime import datetime
from dataclasses import dataclass, replace
import functools
import os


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
        return extract_data_by_eliminator(file_path, encoding, spec, eliminator=eliminator)
        ### first step call readfile_dec wrapper func ###
    else:
        return extract_data_by_position(file_path, encoding, spec)
        ### first step call readfile_dec wrapper func ###

@readfile_dec
def extract_data_by_position(line, spec, **kwargs):
    """
    Extract values from a fixed-width txt line using the spec (list of data_extract).
    - is_section=True  : value = first character of the line (to be matched against section field)
    - is_section=False : value = substring by position (1-based, inclusive end)
    Returns a list of data_extract copies with value populated.
    """
    result = []
    for entry in spec:
        print(f"current_entry: {entry}")
        if entry.is_section:
            # Mark the section identifier field; value is the first char of the line
            current_section = line[0] if line else ''
            if entry.section == current_section:
                start = entry.position[0] - 1   # convert 1-based start to 0-based index
                end   = entry.position[1]       # inclusive end → Python slice exclusive end needs no -1
                value = line[start:end] if line else ''
            else:
                continue
        else:
            # Entry for none section it's just only detail 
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
    result = []
    for i, entry in enumerate(spec):
        if entry.is_section:
            value = line[0] if line else ''
        else:
            print(f"tokens[{i}]: {tokens[i] if i < len(tokens) else ''}")
            value = tokens[i] if i < len(tokens) else ''
        result.append(replace(entry, value=value))
    return result
