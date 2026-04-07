import pathlib
import json
import sys
from datetime import datetime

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
    return datetime.now().strftime("%d%m%Y%H%M%S")

# Initialize global variable so it can be imported by ImportData.py and ExportExcel.py
global_config = load_config()
base_path = global_config.get("base_path", "")
