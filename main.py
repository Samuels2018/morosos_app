import sys
from pathlib import Path

# Ensure the package directory is importable when running as a script.
APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

from ui.main_window import main

if __name__ == "__main__":
    main()
