#!/usr/bin/env bash
# Reusable Linux startup/verification command; no runtime dependencies for Outlook.
set -euo pipefail
cd "$(dirname "$0")/.."
python tools/check_vba_static.py
python -m py_compile tools/check_vba_static.py
python -m unittest discover -s tests -p 'test_*.py' -v
git diff --check
