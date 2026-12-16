"""
Kenyan Statutory Payroll, KRA P9 & PDF Payslip Automation Engine (2026 Rates) - v2
- Reads 'Employee_data' (and 'Department' from 'Payroll_Calc') in 'PAYROLL PRACT 2025.xlsx'
- Computes PAYE, NSSF (Year 4 limits: KES 9,000 / KES 108,000), SHIF (2.75%, min 300),
  Affordable Housing Levy (1.5%), reliefs, post-tax 'Other Deduction', and employer contributions
  (NSSF, Housing Levy, NITA)
- Exports: CSV summary, multi-sheet Excel, individual A4 PDF payslips
- Supports single runs and automatic workbook watching (--watch)

Changes in v2
  * Pay period label is now human-readable and separate from the folder tag (fixes watch mode)
  * Watch loop survives half-saved/corrupt workbooks and overwrites one folder (no pile-up)
  * Employee IDs normalised ("101" == 101 == 101.0) so departments always match
  * Non-residents taxed at flat 30%, no reliefs
  * Pre-tax deductions capped (KES 30,000/month)
  * NITA levy (KES 50/employee/month) added to employer cost
  * P9 sheet renamed to an annualised projection (it is not a real P9)
  * 'Other Deduction' capped so take-home can never go negative (flagged in a Note column)
  * NSSF simplified; optional pensionable basis (--nssf-basis basic|gross)
  * Each statutory figure is rounded at source so payslips foot exactly
"""

import argparse
import shutil
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas


DEFAULT_COMPANY_NAME = "SAM Consultancy"

# --- Statutory constants (review each year) --------------------------------
NSSF_RATE = 0.06
NSSF_UPPER_LIMIT = 108000.0
SHIF_RATE = 0.0275
SHIF_MIN = 300.0
HOUSING_RATE = 0.015
PERSONAL_RELIEF = 2400.0
INSURANCE_RELIEF_RATE = 0.15
INSURANCE_RELIEF_CAP = 5000.0
PRE_TAX_DEDUCTION_CAP = 30000.0      # e.g. pension contributions, per month
NON_RESIDENT_RATE = 0.30
NITA_PER_EMPLOYEE = 50.0


def r2(x: float) -> float:
    return round(float(x), 2)


def normalize_id(value) -> str:
    """Makes 101, 101.0 and ' 101 ' all become '101'."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    s = str(value).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


# ---------------------------------------------------------------------------
# 1. STATUTORY CALCULATION ENGINE
# ---------------------------------------------------------------------------
def calculate_nssf(pensionable_pay: float) -> float:
    """6% NSSF (employee or matching employer) on pay up to KES 108,000 (max KES 6,480)."""
    if pensionable_pay <= 0:
        return 0.0
    return r2(min(pensionable_pay, NSSF_UPPER_LIMIT) * NSSF_RATE)


def calculate_shif(gross_salary: float) -> float:
    """SHIF at 2.75% of gross, minimum KES 300."""
    if gross_salary <= 0:
        return 0.0
    return r2(max(SHIF_MIN, gross_salary * SHIF_RATE))


def calculate_housing_levy(gross_salary: float) -> float:
    """1.5% Affordable Housing Levy (employee or matching employer share)."""
    if gross_salary <= 0:
        return 0.0
    return r2(gross_salary * HOUSING_RATE)


def calculate_insurance_relief(monthly_insurance_premium: float) -> float:
    """15% of qualifying premiums, capped at KES 5,000/month."""
    if monthly_insurance_premium <= 0:
        return 0.0
    return r2(min(INSURANCE_RELIEF_CAP, monthly_insurance_premium * INSURANCE_RELIEF_RATE))


def calculate_paye(
    gross_salary: float,
    nssf_deduction: float,
    shif_deduction: float,
    housing_levy_employee: float,
    extra_pre_tax_deductions: float = 0.0,
    personal_relief: float = PERSONAL_RELIEF,
    insurance_relief: float = 0.0,
    is_resident: bool = True,
) -> tuple[float, float, float]:
    """Returns (taxable_pay, gross_tax_before_relief, net_paye)."""
    capped_pre_tax = min(max(0.0, extra_pre_tax_deductions), PRE_TAX_DEDUCTION_CAP)
    taxable_pay = max(
        0.0,
        gross_salary - nssf_deduction - shif_deduction - housing_levy_employee - capped_pre_tax,
    )

    # Non-residents: flat rate, no personal or insurance relief
    if not is_resident:
        gross_tax = taxable_pay * NON_RESIDENT_RATE
        return r2(taxable_pay), r2(gross_tax), r2(gross_tax)

    band1_cap, band2_cap, band3_cap, band4_cap = 24000.0, 32333.0, 500000.0, 800000.0
    band2_width = band2_cap - band1_cap
    band3_width = band3_cap - band2_cap
    band4_width = band4_cap - band3_cap

    if taxable_pay <= band1_cap:
        gross_tax = taxable_pay * 0.10
    elif taxable_pay <= band2_cap:
        gross_tax = band1_cap * 0.10 + (taxable_pay - band1_cap) * 0.25
    elif taxable_pay <= band3_cap:
        gross_tax = band1_cap * 0.10 + band2_width * 0.25 + (taxable_pay - band2_cap) * 0.30
    elif taxable_pay <= band4_cap:
        gross_tax = (
            band1_cap * 0.10 + band2_width * 0.25 + band3_width * 0.30
            + (taxable_pay - band3_cap) * 0.325
        )
    else:
        gross_tax = (
            band1_cap * 0.10 + band2_width * 0.25 + band3_width * 0.30 + band4_width * 0.325
            + (taxable_pay - band4_cap) * 0.35
        )

    gross_tax = r2(gross_tax)
    total_relief = max(0.0, personal_relief) + max(0.0, insurance_relief)
    net_paye = r2(max(0.0, gross_tax - total_relief))
    return r2(taxable_pay), gross_tax, net_paye


# ---------------------------------------------------------------------------
# 2. EXCEL WORKBOOK LOADER
# ---------------------------------------------------------------------------
def load_employee_data_sheet(
    xlsx_path: str | Path,
    sheet_name: str = "Employee_data",
    calc_sheet_name: str = "Payroll_Calc",
) -> tuple[list[dict], dict[str, dict]]:
    """Loads employee rows (and Department from 'Payroll_Calc' if present)."""
    path = Path(xlsx_path)
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")

    dept_by_emp: dict[str, str] = {}
    try:
        calc_df = pd.read_excel(path, sheet_name=calc_sheet_name, engine="openpyxl")
        calc_df.columns = [str(c).strip() for c in calc_df.columns]
        if "Emp No" in calc_df.columns and "Department" in calc_df.columns:
            for _, crow in calc_df.iterrows():
                eid = normalize_id(crow.get("Emp No"))
                dept = "" if pd.isna(crow.get("Department")) else str(crow.get("Department")).strip()
                if eid:
                    dept_by_emp[eid] = dept
    except ValueError:
        print(f"Note: sheet '{calc_sheet_name}' not found; departments will be blank.")

    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]

    def text(row, col):
        v = row.get(col)
        return "" if v is None or pd.isna(v) else str(v).strip()

    payroll_records, meta_by_emp = [], {}

    for _, row in df.iterrows():
        emp_no = normalize_id(row.get("Emp No"))
        name = text(row, "Name")
        basic_pay = pd.to_numeric(row.get("Basic Pay"), errors="coerce")

        if not emp_no or not name or pd.isna(basic_pay):
            continue

        allowances_val = pd.to_numeric(row.get("Allowances"), errors="coerce")
        other_ded_val = pd.to_numeric(row.get("Other Deduction"), errors="coerce")
        ins_val = pd.to_numeric(row.get("Insurance Premium"), errors="coerce") if "Insurance Premium" in df.columns else None
        pre_tax_val = pd.to_numeric(row.get("Pre-Tax Deduction"), errors="coerce") if "Pre-Tax Deduction" in df.columns else None

        is_resident = True
        if "Is Resident" in df.columns and not pd.isna(row.get("Is Resident")):
            raw_res = row.get("Is Resident")
            is_resident = raw_res if isinstance(raw_res, bool) else str(raw_res).strip().lower() in {"true", "1", "yes", "y"}

        basic = float(basic_pay)
        allowances = 0.0 if pd.isna(allowances_val) else float(allowances_val)
        other_deduction = 0.0 if pd.isna(other_ded_val) else float(other_ded_val)
        ins_prem = 0.0 if (ins_val is None or pd.isna(ins_val)) else float(ins_val)
        extra_pre = 0.0 if (pre_tax_val is None or pd.isna(pre_tax_val)) else float(pre_tax_val)

        payroll_records.append({
            "emp_id": emp_no,
            "name": name,
            "basic_pay": basic,
            "gross_salary": basic + allowances,
            "insurance_premium": ins_prem,
            "extra_pre_tax_deductions": extra_pre,
            "is_resident": is_resident,
        })

        meta_by_emp[emp_no] = {
            "Department": dept_by_emp.get(emp_no, ""),
            "ID No": text(row, "ID No"),
            "KRA Pin": text(row, "KRA Pin"),
            "NSSF No": text(row, "NSSF No"),
            "SHIF No": text(row, "SHIF No"),
            "Basic Pay (KES)": r2(basic),
            "Allowances (KES)": r2(allowances),
            "Other Deduction (KES)": r2(other_deduction),
        }

    return payroll_records, meta_by_emp


# ---------------------------------------------------------------------------
# 3. BATCH PAYROLL & SCHEDULE BUILDERS
# ---------------------------------------------------------------------------
def process_payroll(
    employee_data: list[dict],
    meta_by_emp: dict[str, dict] | None = None,
    company_name: str = DEFAULT_COMPANY_NAME,
    nssf_basis: str = "gross",
) -> pd.DataFrame:
    meta_by_emp = meta_by_emp or {}
    rows = []

    for emp in employee_data:
        emp_id = emp["emp_id"]
        meta = meta_by_emp.get(emp_id, {})
        notes = []

        gross = float(emp["gross_salary"])
        basic = float(emp.get("basic_pay", gross))
        insurance_premium = float(emp.get("insurance_premium", 0.0))
        extra_pre_tax = float(emp.get("extra_pre_tax_deductions", 0.0))
        is_resident = bool(emp.get("is_resident", True))
        other_deduction = float(meta.get("Other Deduction (KES)", 0.0))

        if extra_pre_tax > PRE_TAX_DEDUCTION_CAP:
            notes.append(f"Pre-tax deduction capped at {PRE_TAX_DEDUCTION_CAP:,.0f}")
            extra_pre_tax = PRE_TAX_DEDUCTION_CAP

        pensionable = basic if nssf_basis == "basic" else gross
        nssf_emp = calculate_nssf(pensionable)
        shif_emp = calculate_shif(gross)
        housing_emp = calculate_housing_levy(gross)

        personal_relief = PERSONAL_RELIEF if is_resident else 0.0
        insurance_relief = calculate_insurance_relief(insurance_premium) if is_resident else 0.0

        taxable_pay, gross_tax, paye = calculate_paye(
            gross_salary=gross,
            nssf_deduction=nssf_emp,
            shif_deduction=shif_emp,
            housing_levy_employee=housing_emp,
            extra_pre_tax_deductions=extra_pre_tax,
            personal_relief=personal_relief,
            insurance_relief=insurance_relief,
            is_resident=is_resident,
        )

        statutory = r2(nssf_emp + shif_emp + housing_emp + paye)
        net_before_other = r2(gross - statutory)

        if other_deduction > net_before_other:
            notes.append(f"Other Deduction reduced from {other_deduction:,.2f} to {max(net_before_other, 0):,.2f}")
            other_deduction = max(net_before_other, 0.0)
        if not is_resident:
            notes.append("Non-resident: flat 30%, no reliefs")

        take_home = r2(net_before_other - other_deduction)
        total_deductions = r2(statutory + other_deduction)

        nssf_er = calculate_nssf(pensionable)
        housing_er = calculate_housing_levy(gross)
        nita = NITA_PER_EMPLOYEE
        total_er_contrib = r2(nssf_er + housing_er + nita)

        rows.append({
            "Company Name": company_name,
            "Employee ID": emp_id,
            "Employee Name": emp["name"],
            "Department": meta.get("Department", ""),
            "KRA Pin": meta.get("KRA Pin", ""),
            "NSSF No": meta.get("NSSF No", ""),
            "SHIF No": meta.get("SHIF No", ""),
            "Basic Pay (KES)": meta.get("Basic Pay (KES)", r2(gross)),
            "Allowances (KES)": meta.get("Allowances (KES)", 0.0),
            "Gross Salary (KES)": r2(gross),
            "NSSF Emp (KES)": nssf_emp,
            "SHIF Emp (KES)": shif_emp,
            "Housing Levy Emp (KES)": housing_emp,
            "Taxable Pay (KES)": taxable_pay,
            "Gross Tax (KES)": gross_tax,
            "Personal Relief (KES)": r2(personal_relief),
            "Insurance Relief (KES)": insurance_relief,
            "PAYE (KES)": paye,
            "Statutory Deductions (KES)": statutory,
            "Net Pay (KES)": net_before_other,
            "Other Deduction (KES)": r2(other_deduction),
            "Total Deductions (KES)": total_deductions,
            "Final Take-Home (KES)": take_home,
            "NSSF Employer (KES)": nssf_er,
            "Housing Levy Employer (KES)": housing_er,
            "NITA Levy (KES)": r2(nita),
            "Total Employer Contrib (KES)": total_er_contrib,
            "Total Employer Cost (KES)": r2(gross + total_er_contrib),
            "Notes": "; ".join(notes),
        })

    return pd.DataFrame(rows)


def build_payslips_df(df: pd.DataFrame) -> pd.DataFrame:
    return df[[
        "Company Name", "Employee ID", "Employee Name", "Department", "KRA Pin",
        "Basic Pay (KES)", "Allowances (KES)", "Gross Salary (KES)",
        "NSSF Emp (KES)", "SHIF Emp (KES)", "Housing Levy Emp (KES)", "PAYE (KES)",
        "Other Deduction (KES)", "Total Deductions (KES)", "Final Take-Home (KES)",
    ]].copy()


def build_employer_costs_df(df: pd.DataFrame) -> pd.DataFrame:
    return df[[
        "Company Name", "Employee ID", "Employee Name", "Department",
        "Gross Salary (KES)", "NSSF Employer (KES)", "Housing Levy Employer (KES)",
        "NITA Levy (KES)", "Total Employer Contrib (KES)", "Total Employer Cost (KES)",
    ]].copy()


def build_annual_projection_df(df: pd.DataFrame, months: int = 12) -> pd.DataFrame:
    """
    Annualised PROJECTION (current month x 12). This is NOT a statutory P9:
    a real P9 must be built from the actual monthly runs (joiners, leavers, pay changes).
    """
    out = []
    for _, r in df.iterrows():
        nssf_yr = r2(r["NSSF Emp (KES)"] * months)
        shif_yr = r2(r["SHIF Emp (KES)"] * months)
        hl_yr = r2(r["Housing Levy Emp (KES)"] * months)
        out.append({
            "Company Name": r.get("Company Name", DEFAULT_COMPANY_NAME),
            "Employee ID": r["Employee ID"],
            "Employee Name": r["Employee Name"],
            "KRA Pin": r["KRA Pin"],
            "Annual Gross Pay (A)": r2(r["Gross Salary (KES)"] * months),
            "Annual NSSF (E1)": nssf_yr,
            "Annual SHIF": shif_yr,
            "Annual Housing Levy": hl_yr,
            "Total Allowable Deductions (G)": r2(nssf_yr + shif_yr + hl_yr),
            "Chargeable Pay (H = A - G)": r2(r["Taxable Pay (KES)"] * months),
            "Tax Charged (J)": r2(r["Gross Tax (KES)"] * months),
            "Personal Relief (K)": r2(r["Personal Relief (KES)"] * months),
            "Insurance Relief": r2(r["Insurance Relief (KES)"] * months),
            "Annual PAYE Projected (L)": r2(r["PAYE (KES)"] * months),
        })
    return pd.DataFrame(out)


# ---------------------------------------------------------------------------
# 4. EXCEL FORMATTING & PDF PAYSLIPS
# ---------------------------------------------------------------------------
def _format_sheet_with_totals(ws, numeric_start_col: int) -> None:
    max_row, max_col = ws.max_row, ws.max_column
    totals_row = max_row + 1

    ws.cell(row=totals_row, column=1, value="TOTAL")
    ws.cell(row=totals_row, column=2, value=f"{max_row - 1} Employees")

    for r in range(2, max_row + 1):
        for ci in range(numeric_start_col, max_col + 1):
            c = ws.cell(row=r, column=ci)
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"

    for ci in range(numeric_start_col, max_col + 1):
        vals = [
            ws.cell(row=r, column=ci).value
            for r in range(2, max_row + 1)
            if isinstance(ws.cell(row=r, column=ci).value, (int, float))
        ]
        if not vals:
            continue
        cell = ws.cell(row=totals_row, column=ci, value=round(sum(vals), 2))
        cell.number_format = "#,##0.00"

    bold = Font(bold=True)
    fill = PatternFill(start_color="EAECEF", end_color="EAECEF", fill_type="solid")
    border = Border(top=Side(style="thin"), bottom=Side(style="double"))
    for ci in range(1, max_col + 1):
        cell = ws.cell(row=totals_row, column=ci)
        cell.font, cell.fill, cell.border = bold, fill, border

    for col in ws.columns:
        letter = col[0].column_letter
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[letter].width = min(max(max_len + 4, 14), 60)


def generate_pdf_payslips(
    df: pd.DataFrame,
    pdf_dir: Path,
    pay_period_label: str,
    company_name: str = DEFAULT_COMPANY_NAME,
) -> list[Path]:
    """Generates one formatted A4 PDF payslip per employee."""
    pdf_dir.mkdir(parents=True, exist_ok=True)
    generated = []

    for _, row in df.iterrows():
        emp_id = row["Employee ID"]
        emp_company = row.get("Company Name") or company_name
        safe_name = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in row["Employee Name"])
        pdf_path = pdf_dir / f"Payslip_{emp_id}_{safe_name}.pdf"

        c = canvas.Canvas(str(pdf_path), pagesize=A4)
        width, height = A4
        y = height - 50

        c.setFillColor(colors.HexColor("#1F3A60"))
        c.rect(40, y - 42, width - 80, 52, fill=1, stroke=0)
        c.setFillColor(colors.white)
        c.setFont("Helvetica-Bold", 14)
        c.drawString(55, y - 15, emp_company.upper())
        c.setFont("Helvetica-Bold", 10.5)
        c.drawString(55, y - 31, "EMPLOYEE PAYSLIP")
        c.setFont("Helvetica", 10)
        c.drawRightString(width - 55, y - 22, f"Pay Period: {pay_period_label}")

        y -= 66
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(50, y, f"Employee Name: {row['Employee Name']}")
        c.drawString(330, y, f"Employee ID: {emp_id}")
        y -= 16
        c.setFont("Helvetica", 9.5)
        c.drawString(50, y, f"Department: {row['Department'] or 'N/A'}")
        c.drawString(330, y, f"KRA PIN: {row['KRA Pin'] or 'N/A'}")
        y -= 16
        c.drawString(50, y, f"NSSF No: {row['NSSF No'] or 'N/A'}")
        c.drawString(330, y, f"SHIF No: {row['SHIF No'] or 'N/A'}")

        def section(title, y):
            c.setFillColor(colors.HexColor("#EAECEF"))
            c.rect(45, y - 16, width - 90, 20, fill=1, stroke=0)
            c.setFillColor(colors.black)
            c.setFont("Helvetica-Bold", 10)
            c.drawString(55, y - 11, title)
            c.drawRightString(width - 55, y - 11, "AMOUNT (KES)")

        y -= 28
        section("EARNINGS", y)
        y -= 32
        c.setFont("Helvetica", 9.5)
        for label, val in [("Basic Pay", row["Basic Pay (KES)"]), ("Allowances", row["Allowances (KES)"])]:
            c.drawString(55, y, label)
            c.drawRightString(width - 55, y, f"{val:,.2f}")
            y -= 16
        c.setFont("Helvetica-Bold", 10)
        c.line(45, y + 6, width - 45, y + 6)
        c.drawString(55, y - 8, "GROSS PAY")
        c.drawRightString(width - 55, y - 8, f"{row['Gross Salary (KES)']:,.2f}")

        y -= 34
        section("STATUTORY & OTHER DEDUCTIONS", y)
        y -= 32
        c.setFont("Helvetica", 9.5)
        for label, val in [
            ("NSSF Contribution (Employee)", row["NSSF Emp (KES)"]),
            ("SHIF Contribution (2.75%)", row["SHIF Emp (KES)"]),
            ("Affordable Housing Levy (1.5%)", row["Housing Levy Emp (KES)"]),
            ("PAYE (Net of Reliefs)", row["PAYE (KES)"]),
            ("Other Deductions", row["Other Deduction (KES)"]),
        ]:
            c.drawString(55, y, label)
            c.drawRightString(width - 55, y, f"{val:,.2f}")
            y -= 16
        c.setFont("Helvetica-Bold", 10)
        c.line(45, y + 6, width - 45, y + 6)
        c.drawString(55, y - 8, "TOTAL DEDUCTIONS")
        c.drawRightString(width - 55, y - 8, f"{row['Total Deductions (KES)']:,.2f}")

        y -= 34
        c.setFillColor(colors.HexColor("#E6F4EA"))
        c.rect(45, y - 20, width - 90, 26, fill=1, stroke=0)
        c.setFillColor(colors.HexColor("#137333"))
        c.setFont("Helvetica-Bold", 11)
        c.drawString(55, y - 11, "NET TAKE-HOME PAY")
        c.drawRightString(width - 55, y - 11, f"KES {row['Final Take-Home (KES)']:,.2f}")

        y -= 45
        c.setFillColor(colors.HexColor("#5F6368"))
        c.setFont("Helvetica-Oblique", 8.5)
        c.drawString(
            50, y,
            f"Employer contributions (not deducted from pay): "
            f"NSSF KES {row['NSSF Employer (KES)']:,.2f} | "
            f"Housing Levy KES {row['Housing Levy Employer (KES)']:,.2f} | "
            f"NITA KES {row['NITA Levy (KES)']:,.2f}",
        )

        c.showPage()
        c.save()
        generated.append(pdf_path)

    return generated


# ---------------------------------------------------------------------------
# 5. PIPELINE & WATCHER
# ---------------------------------------------------------------------------
def run_full_payroll_pipeline(
    source_xlsx: str | Path,
    output_dir: str = "payroll_exports",
    pay_period: str | None = None,        # folder / file tag, e.g. "2026_12"
    pay_period_label: str | None = None,  # printed on payslips, e.g. "December 2026"
    company_name: str = DEFAULT_COMPANY_NAME,
    nssf_basis: str = "gross",
) -> dict:
    """Excel load -> calculations -> CSV, 4-sheet Excel & PDF payslips (one folder, overwritten)."""
    now = datetime.now()
    period_tag = pay_period or now.strftime("%Y_%m")
    period_label = pay_period_label or now.strftime("%B %Y")

    out_path = Path(output_dir) / period_tag
    out_path.mkdir(parents=True, exist_ok=True)

    employees, emp_meta = load_employee_data_sheet(source_xlsx, sheet_name="Employee_data")
    if not employees:
        raise ValueError("No valid employee rows found in 'Employee_data'.")

    payroll_df = process_payroll(employees, emp_meta, company_name, nssf_basis)
    payslips_df = build_payslips_df(payroll_df)
    employer_df = build_employer_costs_df(payroll_df)
    projection_df = build_annual_projection_df(payroll_df, months=12)

    csv_file = out_path / f"payroll_{period_tag}.csv"
    xlsx_file = out_path / f"payroll_{period_tag}_multisheet.xlsx"
    pdf_folder = out_path / "pdf_payslips"

    # Remove stale PDFs (e.g. employees removed since last run)
    if pdf_folder.exists():
        shutil.rmtree(pdf_folder)

    payroll_df.to_csv(csv_file, index=False)

    with pd.ExcelWriter(xlsx_file, engine="openpyxl") as writer:
        payroll_df.to_excel(writer, sheet_name="Payroll_Summary", index=False)
        employer_df.to_excel(writer, sheet_name="Employer_Costs", index=False)
        payslips_df.to_excel(writer, sheet_name="Payslips", index=False)
        projection_df.to_excel(writer, sheet_name="Annual_Projection", index=False)

    wb = load_workbook(xlsx_file)
    _format_sheet_with_totals(wb["Payroll_Summary"], numeric_start_col=8)
    _format_sheet_with_totals(wb["Employer_Costs"], numeric_start_col=5)
    _format_sheet_with_totals(wb["Payslips"], numeric_start_col=6)
    _format_sheet_with_totals(wb["Annual_Projection"], numeric_start_col=5)
    wb.save(xlsx_file)

    pdf_files = generate_pdf_payslips(payroll_df, pdf_folder, period_label, company_name)

    return {
        "company_name": company_name,
        "period_label": period_label,
        "df": payroll_df,
        "csv_file": csv_file,
        "xlsx_file": xlsx_file,
        "pdf_files": pdf_files,
    }


def watch_workbook(
    source_xlsx: str | Path,
    output_dir: str = "payroll_exports",
    poll_seconds: int = 3,
    company_name: str = DEFAULT_COMPANY_NAME,
    nssf_basis: str = "gross",
) -> None:
    """Re-runs payroll whenever the workbook is saved. Always writes to <outdir>/watch_latest."""
    path = Path(source_xlsx)
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")

    last_ok_mtime = None
    last_error_msg = None
    print(f"Watching '{path}' for {company_name} every {poll_seconds}s... (Ctrl+C to stop)")

    while True:
        try:
            current_mtime = path.stat().st_mtime
            if current_mtime != last_ok_mtime:
                res = run_full_payroll_pipeline(
                    path,
                    output_dir=output_dir,
                    pay_period="watch_latest",
                    pay_period_label=datetime.now().strftime("%B %Y"),
                    company_name=company_name,
                    nssf_basis=nssf_basis,
                )
                last_ok_mtime = current_mtime
                last_error_msg = None
                print(
                    f"[{datetime.now():%H:%M:%S}] [{res['company_name']}] Updated -> "
                    f"Excel: {res['xlsx_file']} | PDFs: {len(res['pdf_files'])} generated"
                )
        except KeyboardInterrupt:
            print("Stopped.")
            return
        except Exception as exc:  # half-saved file, locked file, bad data: log once, retry later
            msg = f"{type(exc).__name__}: {exc}"
            if msg != last_error_msg:
                print(f"[{datetime.now():%H:%M:%S}] Run failed, will retry on next change/poll -> {msg}")
                last_error_msg = msg
        time.sleep(poll_seconds)


if __name__ == "__main__":
    default_workbook = str(Path(__file__).parent / "data" / "sample_employees.xlsx")

    parser = argparse.ArgumentParser(description="All-in-One Kenyan Payroll Automation Engine")
    parser.add_argument("--input", default=default_workbook, help="Path to source Excel workbook")
    parser.add_argument("--outdir", default="payroll_exports", help="Output folder")
    parser.add_argument("--period", default=None, help="Folder/file tag, e.g. 2026_12")
    parser.add_argument("--label", default=None, help="Label printed on payslips, e.g. 'December 2026'")
    parser.add_argument("--company", default=DEFAULT_COMPANY_NAME, help="Company name")
    parser.add_argument("--nssf-basis", choices=["gross", "basic"], default="gross",
                        help="Pay used for NSSF: gross (default) or basic only")
    parser.add_argument("--watch", action="store_true", help="Watch workbook and auto-run on save")
    args = parser.parse_args()

    if args.watch:
        watch_workbook(args.input, output_dir=args.outdir, company_name=args.company, nssf_basis=args.nssf_basis)
    else:
        result = run_full_payroll_pipeline(
            args.input,
            output_dir=args.outdir,
            pay_period=args.period,
            pay_period_label=args.label,
            company_name=args.company,
            nssf_basis=args.nssf_basis,
        )
        print("=" * 110)
        print(f"   {result['company_name'].upper()} - PAYROLL RUN COMPLETE ({result['period_label']})")
        print("=" * 110)
        print(result["df"][["Employee ID", "Employee Name", "Department", "Gross Salary (KES)",
                            "PAYE (KES)", "Final Take-Home (KES)", "Notes"]].to_string(index=False))
        print(f"\nCSV Export:        {result['csv_file']}")
        print(f"Multi-Sheet Excel: {result['xlsx_file']}")
        print("Excel Sheets:      Payroll_Summary, Employer_Costs, Payslips, Annual_Projection")
        print(f"PDF Payslips ({len(result['pdf_files'])}): {result['pdf_files'][0].parent}")
