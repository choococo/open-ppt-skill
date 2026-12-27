#!/usr/bin/env python3
"""Zero-install wrapper so any Agent Skill runner can invoke LocalDeck directly."""

from __future__ import annotations

import sys
from pathlib import Path

SRC_DIR = Path(__file__).resolve().parents[3] / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

from localdeck.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())
