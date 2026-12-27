#!/usr/bin/env python3
"""Zero-install & standalone-hub wrapper for invoking OpenPPT from any Agent Skill runner."""

from __future__ import annotations

import sys
from pathlib import Path


def _load_main():
    # 1. Prefer installed `openppt` package (supports standalone `npx skills add` installs)
    try:
        from openppt.cli import main

        return main
    except ImportError:
        pass

    # 2. Fallback to sibling monorepo `src/` (supports `git clone` + symlink installs)
    src_dir = Path(__file__).resolve().parents[3] / "src"
    if (src_dir / "openppt").is_dir():
        if str(src_dir) not in sys.path:
            sys.path.insert(0, str(src_dir))
        from openppt.cli import main

        return main

    print(
        "Error: `openppt` Python package is not installed.\n"
        "Install it once with:\n"
        "  pip install openppt\n"
        "or from the cloned repository:\n"
        "  pip install -e /path/to/open-ppt-skill",
        file=sys.stderr,
    )
    sys.exit(2)


if __name__ == "__main__":
    sys.exit(_load_main()())
