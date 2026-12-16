"""Creates data/sample_employees.xlsx with entirely fictional employees."""
from pathlib import Path
import pandas as pd

employees = pd.DataFrame({
    "Emp No": [101, 102, 103, 104, 105, 106],
    "Name": ["Amina Wanjiru", "Brian Otieno", "Catherine Mutua", "David Kiptoo", "Esther Achieng", "Frank Mwangi"],
    "ID No": [10000001, 10000002, 10000003, 10000004, 10000005, 10000006],
    "KRA Pin": [f"A00000000{i}X" for i in range(1, 7)],
    "NSSF No": [f"NSSF-000{i}" for i in range(1, 7)],
    "SHIF No": [f"SHIF-000{i}" for i in range(1, 7)],
    "Basic Pay": [45000, 120000, 18000, 250000, 85000, 60000],
    "Allowances": [5000, 15000, 0, 50000, 10000, 0],
    "Other Deduction": [1000, 0, 2000, 0, 5000, 0],
    "Insurance Premium": [0, 8000, 0, 20000, 0, 0],
    "Pre-Tax Deduction": [0, 0, 0, 30000, 0, 0],
    "Is Resident": [True, True, True, True, True, False],
})
departments = pd.DataFrame({
    "Emp No": employees["Emp No"],
    "Department": ["Finance", "Operations", "Admin", "Management", "HR", "IT"],
})

out = Path(__file__).parent / "data" / "sample_employees.xlsx"
out.parent.mkdir(exist_ok=True)
with pd.ExcelWriter(out) as w:
    employees.to_excel(w, sheet_name="Employee_data", index=False)
    departments.to_excel(w, sheet_name="Payroll_Calc", index=False)
print(f"Wrote {out}")
