"""Entry point for Format Sync Tool."""

import os
import sys

# Ensure project root is on sys.path when launched directly
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gui.app import launch_gui


if __name__ == "__main__":
    launch_gui()
