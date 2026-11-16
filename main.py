"""Haier Uptime Report Generator - Root Entry Point.

Can be run from command line:
    python main.py
Or double-clicked on Windows.
"""

from __future__ import annotations

import sys
from pathlib import Path

# Ensure 'src' directory is in Python module search path
ROOT_DIR = Path(__file__).resolve().parent
SRC_DIR = ROOT_DIR / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from record_reader import main

if __name__ == "__main__":
    exit_code = main()

    # On Windows, keep the command prompt window open so user can review output
    if sys.platform == "win32":
        try:
            input("\nExecution finished. Press Enter to exit...")
        except (EOFError, KeyboardInterrupt):
            pass

    sys.exit(exit_code)
