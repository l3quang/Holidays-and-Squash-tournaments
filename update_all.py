"""
Full refresh pipeline — updates ALL data AND all HTML pages in one go.

Order matters:
  1. build_holiday_spreadsheet.py  — rebuilds the workbook from hardcoded holiday data
  2. add_squash_sheet.py           — adds/replaces the Squash Junior Events tab
  3. add_psa_sheet.py              — adds/replaces the PSA Events tab (live fetch)
  4. export_and_build.py           — exports sheet JSONs + rebuilds index.html dashboard
  5. build_gantt.py                — rebuilds gantt.html timeline

Run:  python update_all.py
Skip the base rebuild (keep manual workbook edits):  python update_all.py --no-rebuild
"""

import subprocess
import sys
from pathlib import Path

BASE = Path(__file__).parent

scripts = []
if "--no-rebuild" not in sys.argv:
    scripts.append("build_holiday_spreadsheet.py")
scripts += ["add_squash_sheet.py", "add_psa_sheet.py",
            "export_and_build.py", "build_gantt.py"]

for script in scripts:
    print(f"\n{'=' * 70}\n>>> {script}\n{'=' * 70}")
    r = subprocess.run([sys.executable, str(BASE / script)], cwd=BASE)
    if r.returncode:
        print(f"\n!! {script} failed with exit code {r.returncode} — stopping.")
        sys.exit(r.returncode)

print("\nAll done — workbook, index.html and gantt.html are up to date.")
