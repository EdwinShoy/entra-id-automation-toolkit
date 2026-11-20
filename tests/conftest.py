"""Shared pytest setup.

src/python isn't an installable package, so put it on the import path here
once instead of repeating sys.path hacks in every test file.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src" / "python"))
