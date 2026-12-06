"""PyInstaller entry point for the headless CLI. See gui_entry.py for why.

``freeze_support`` is kept as a safeguard: should anything start a process pool, a
frozen build without this call re-runs the whole program in every worker.
"""

from multiprocessing import freeze_support

from pharmparser.cli import main

if __name__ == "__main__":
    freeze_support()
    raise SystemExit(main())
