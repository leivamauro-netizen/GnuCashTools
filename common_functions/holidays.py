# ===============================================================================================
# holidays.py 
# -----------------------------------------------------------------------------------------------
# Load holidays table and return a list with holiday dates
# ===============================================================================================

import csv
from datetime import datetime
from pathlib import Path
from common_functions import config as cfg    

def get_holidays():
    # Config is loaded here (not at module-import time) so importing this module never touches
    # disk by itself, and each call reflects the current config.json instead of a value cached
    # once at the moment the module was first imported.
    config = cfg.load_config()
    holiday_list = []
    # Fetch CSV path from config, defaulting to 'holidays.csv'
    holidays_filepath = config.get("holidays_file")
    
    # Validation: check if path exists
    if not holidays_filepath:
        print("Error: Parameter 'holidays_file' not found in config.json")
        return []
    elif not Path(holidays_filepath).is_file(): 
        print(f"Error: holidays.csv file not found at '{holidays_filepath}'")
        return []

    try: 
        with open(holidays_filepath, mode="r", encoding="utf-8-sig") as file:
            reader = csv.reader(file)
            
            # Skip header row
            next(reader, None)
            
            for line_num, row in enumerate(reader, start=2):
                if row and row[0].strip():
                    # Parse date formatted as DD/MM/YYYY. Each row is parsed independently so a
                    # single malformed date only skips that row instead of discarding the whole
                    # holiday calendar (which would silently break business-day calculations).
                    try:
                        date_val = datetime.strptime(row[0].strip(), "%d/%m/%Y").date()
                        holiday_list.append(date_val)
                    except ValueError:
                        print(f"Warning: skipping invalid date '{row[0].strip()}' "
                              f"at {holidays_filepath}:{line_num} (expected DD/MM/YYYY)")
        
        return holiday_list

    except (OSError, csv.Error) as e:
        print(f"Error loading holidays file at {holidays_filepath}: {e}")
        return []

if __name__ == "__main__":
    # Test the function
    holidays = get_holidays()
    for h in holidays:
        print(h)