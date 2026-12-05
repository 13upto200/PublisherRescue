"""Module entry point for `python -m pub_rescue` and PyInstaller frozen executable."""

from pub_rescue.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
