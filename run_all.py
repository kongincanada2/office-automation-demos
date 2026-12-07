"""Regenerate the fictional sample data and run all three demos."""
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STEPS = [
    ("demo1_merge_clean", ["make_sample_data.py", "merge_clean.py"]),
    ("demo2_pdf_invoices", ["make_sample_pdfs.py", "extract_invoices.py"]),
    ("demo3_monthly_report", ["make_sample_data.py", "monthly_report.py"]),
]

for folder, scripts in STEPS:
    print(f"\n=== {folder} ===")
    for script in scripts:
        subprocess.run([sys.executable, script], cwd=ROOT / folder, check=True)
