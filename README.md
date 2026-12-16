# Kenya Payroll Engine

A Python tool that turns an Excel employee sheet into Kenyan statutory payroll: PAYE, NSSF, SHIF and the Affordable Housing Levy, plus employer costs, a multi-sheet Excel report, a CSV summary and one A4 PDF payslip per employee.

> **Disclaimer:** Rates and rules reflect Kenyan statutory requirements as understood for 2026. This is not tax or legal advice. Verify against current KRA, NSSF and SHA guidance before using it for real payroll. All data in this repo is fictional.

## What it calculates

| Item | Rule used |
|---|---|
| PAYE | 10% to 24,000; 25% to 32,333; 30% to 500,000; 32.5% to 800,000; 35% above (monthly bands) |
| Personal relief | KES 2,400/month (residents only) |
| Insurance relief | 15% of premiums, capped at KES 5,000/month |
| NSSF | 6% of pay up to KES 108,000 (max KES 6,480), employee and employer |
| SHIF | 2.75% of gross, minimum KES 300 |
| Housing Levy | 1.5% of gross, employee and employer |
| NITA | KES 50 per employee per month (employer) |
| Non-residents | Flat 30%, no reliefs |
| Pre-tax deductions | Capped at KES 30,000/month |

NSSF, SHIF and Housing Levy are deducted before PAYE. `Other Deduction` is applied after tax and is capped so take-home never goes negative; any adjustment is noted in the `Notes` column.

## Setup

```bash
git clone https://github.com/<your-username>/kenya-payroll-engine.git
cd kenya-payroll-engine
python -m venv .venv
# Windows: .venv\Scripts\activate   |   macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python make_sample_data.py     # optional: regenerates data/sample_employees.xlsx
```

## Usage

Run once with the bundled sample data:

```bash
python payroll_engine.py
```

Use your own workbook:

```bash
python payroll_engine.py --input "path/to/employees.xlsx" --period 2026_12 --label "December 2026" --company "My Company"
```

Watch the workbook and re-run on every save:

```bash
python payroll_engine.py --input "path/to/employees.xlsx" --watch
```

| Option | Meaning |
|---|---|
| `--input` | Excel workbook (default: `data/sample_employees.xlsx`) |
| `--outdir` | Output folder (default: `payroll_exports`) |
| `--period` | Folder/file tag, e.g. `2026_12` |
| `--label` | Text printed on payslips, e.g. `December 2026` |
| `--company` | Company name on reports and payslips |
| `--nssf-basis` | `gross` (default) or `basic`, the pay NSSF is calculated on |
| `--watch` | Re-run automatically when the workbook is saved (writes to `watch_latest`) |

## Input format

Sheet **`Employee_data`** (required columns: `Emp No`, `Name`, `Basic Pay`):

`Emp No`, `Name`, `ID No`, `KRA Pin`, `NSSF No`, `SHIF No`, `Basic Pay`, `Allowances`, `Other Deduction`

Optional columns: `Insurance Premium`, `Pre-Tax Deduction`, `Is Resident` (TRUE/FALSE).

Sheet **`Payroll_Calc`** (optional): `Emp No`, `Department`.

## Output

Created under `payroll_exports/<period>/`:

- `payroll_<period>.csv`
- `payroll_<period>_multisheet.xlsx` with sheets `Payroll_Summary`, `Employer_Costs`, `Payslips`, `Annual_Projection`
- `pdf_payslips/` with one PDF per employee

## Known limitations

- `Annual_Projection` is the current month multiplied by 12. It is **not** a statutory P9; a real P9 must sum the actual monthly runs, including joiners, leavers and pay changes.
- Other reliefs and allowable deductions (mortgage interest, disability exemption, etc.) are not modelled.
- Rates are hard-coded as constants at the top of `payroll_engine.py` and must be reviewed each year.

## License

MIT. See [LICENSE](LICENSE).
