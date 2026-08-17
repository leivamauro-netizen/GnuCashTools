# ===============================================================================================
# excel_functions.py
# -----------------------------------------------------------------------------------------------       
# Functions to manage Excel files (open, check if locked, etc.)
# ===============================================================================================

import os
import platform
import subprocess
from pathlib import Path

def is_excel_file_locked(file_path):
    file_path = Path(file_path)
    if not file_path.exists():
        return False

    try:
        with open(file_path, 'rb+') as f:
            pass
    except IOError:
        return True  # File is locked (typically Windows/Excel)
    except Exception as e:
        print(f"Unexpected error during file verification: {e}")
        return False

    # On Linux/macOS, LibreOffice/OpenOffice don't take an OS-level lock on the file
    # itself — they create a small sidecar lock file next to it instead. The rb+ check
    # above can't see that, so check for it explicitly as a supplementary signal.
    lock_sidecar = file_path.with_name(f".~lock.{file_path.name}#")
    if lock_sidecar.exists():
        return True

    return False

def open_excel(file_path):
    system = platform.system()
    try:
        if system == "Windows":
            os.startfile(file_path)
        elif system == "Darwin":  # macOS
            subprocess.call(["open", file_path])
        else:  # Linux
            # We use shell=True if xdg-open requires context of terminal
            subprocess.run(["xdg-open", str(file_path)], check=True)
    except Exception as e:
        print(f"File could not be opened automatically: {e}")
        print(f"File path: {file_path}")        