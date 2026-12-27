"""Allow running OpenPPT via `python3 -m openppt`."""

import sys

from openppt.cli import main

if __name__ == "__main__":
    sys.exit(main())
