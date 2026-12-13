"""
make_test_folder.py
-------------------
Creates a folder called 'test_input' with six placeholder CSV files named
like the real treasury exports, so you can test the GUI before the real
dummy data is ready.

Run:  python make_test_folder.py
"""

import os
import pandas as pd

DATE = "20270105"
FILES = [
    f"EOD_PostingReport_ERP_{DATE}2100.csv",
    f"EDW_FI_ALL_{DATE}.csv",
    f"EDW_REPO_ALL_{DATE}.csv",
    f"EDW_MM_ALL_{DATE}.csv",
    f"BONDREPORT_{DATE}.csv",
    f"QUOTES_MM-IDR-INDONIA-1D-BI_{DATE}.csv",
]

os.makedirs("test_input", exist_ok=True)
for name in FILES:
    path = os.path.join("test_input", name)
    pd.DataFrame({"placeholder": [1, 2, 3]}).to_csv(path, index=False)
    print("Created", path)

print("\nDone. In the app, upload all six files from the 'test_input' folder.")
