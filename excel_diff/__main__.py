"""Allow ``python -m excel_diff``."""

from .cli import main

if __name__ == "__main__":
    raise SystemExit(main())
