from __future__ import annotations

"""
PyInstaller entrypoint.

We intentionally import and run mutomo3 as a *package* so that relative imports
inside the package work when bundled into an EXE.
"""

from mutomo3.cli import main


if __name__ == "__main__":
    raise SystemExit(main())

