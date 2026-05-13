"""Simple launcher for the msg2md GUI.

Double-click this file on Windows to start the GUI without using the command line.
"""

import sys
from pathlib import Path

# Ensure the parent directory is on the path so imports work
script_dir = Path(__file__).parent.resolve()
if str(script_dir) not in sys.path:
    sys.path.insert(0, str(script_dir))

from gui.app import run_gui

if __name__ == "__main__":
    run_gui()
