# -------------------------------------------------------------------------------------------
# config.py 
# -------------------------------------------------------------------------------------------
# Load configuration from JSON file
import json
import sys
from pathlib import Path

def load_config():
    """
    Look for config.json in the current script directory or its parent.
    Returns a dictionary with the configuration.
    """
    # Current script directory
    current_dir = Path(__file__).parent
    
    # Possible paths: parent folder/config_data or current folder or parent folder
    search_paths = [
        current_dir.parent / "config_data/config.json",
        current_dir / "config.json",
        current_dir.parent / "config.json"
    ]

    for config_path in search_paths:
        if config_path.exists():
            with open(config_path, 'r', encoding='utf-8') as f:
                return json.load(f)
    
    print(f"""ERROR: Parameters file (config.json) not found.  
        --------------------------------------------------------------------------------------------
        Please define it in {current_dir.parent}/config_data/config.json 
        --------------------------------------------------------------------------------------------    
        The config.json must have 3 parameters:
            "gnucash_file": "/path/to/your/file.gnucash",
            "reports_folder": "/path/to/your/reports/folder",
            "holidays_file": "/path/to/your/config_data/holidays.csv"
        """)    

    sys.exit(1)  # Exit the program if config.json is not found

    return {}
