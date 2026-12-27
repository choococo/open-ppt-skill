"""Allow running LocalDeck via `python3 -m localdeck`."""

import sys

from localdeck.cli import main

if __name__ == "__main__":
    sys.exit(main())
