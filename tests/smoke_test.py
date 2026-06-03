"""Quick local smoke test for the close review project.

This test intentionally avoids network calls and market-data downloads. It
checks that the core files exist and that Python can compile the project
scripts.
"""

from __future__ import annotations

import py_compile
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]

REQUIRED_FILES = [
    PROJECT_ROOT / "scripts" / "fetch_market_data.py",
    PROJECT_ROOT / "scripts" / "generate_close_review.py",
    PROJECT_ROOT / "scripts" / "render_review_image.py",
    PROJECT_ROOT / "scripts" / "render_share_review_image.py",
    PROJECT_ROOT / "scripts" / "run_daily_close_review.ps1",
    PROJECT_ROOT / "templates" / "收盘复盘模板.md",
]

PYTHON_SCRIPTS = [path for path in REQUIRED_FILES if path.suffix == ".py"]


def assert_required_files_exist() -> None:
    missing = [path.relative_to(PROJECT_ROOT) for path in REQUIRED_FILES if not path.exists()]
    if missing:
        joined = ", ".join(str(path) for path in missing)
        raise AssertionError(f"Missing required files: {joined}")


def assert_python_scripts_compile() -> None:
    for script in PYTHON_SCRIPTS:
        py_compile.compile(str(script), doraise=True)


def main() -> None:
    assert_required_files_exist()
    assert_python_scripts_compile()
    print("Smoke test passed: required files exist and Python scripts compile.")


if __name__ == "__main__":
    main()
