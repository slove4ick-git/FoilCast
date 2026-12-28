"""Launcher for the FoilCast GUI (also the PyInstaller entry point)."""
import sys

from foilcast.app import run

if __name__ == "__main__":
    sys.exit(run())
