"""Main entry point for Smart Word Auto Formatter (Windows 11 GUI & CLI)."""

from __future__ import annotations

import sys


def main() -> int:
    # If launched with command-line flags or dragged files onto the EXE, run CLI if flags given;
    # if only .docx paths were dragged onto the EXE icon, pre-load them in the GUI!
    args = sys.argv[1:]
    if any(a.startswith("-") for a in args):
        from cli import run_cli
        return run_cli(args)

    from gui.main_window import launch_gui
    launch_gui(initial_files=args if args else None)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
