# ERP → DigiLocker CSV

Converts the ERP's **Digi Locker Report** Excel export into the CSV format the DigiLocker portal accepts.

## Web version (Vercel)

`public/index.html` + `public/converter.js` form a static site. Pick the Excel file, download the CSV.
The conversion runs entirely in the browser, so **no student data is uploaded anywhere**.

Deploy: import this repo in Vercel. `vercel.json` sets everything (no framework, serves `public/`).

## Offline version (Python)

```
pip install -r python/requirements.txt
python python/erp_to_digilocker.py "Digi Locker Report.xlsx"
```

Creates `Digi Locker Report_DigiLocker.csv` next to the Excel file. Both versions produce identical output.

## Conversion rules

- Theory subject (code ending `T`) + its practical (same code ending `P`) → **one subject**:
  code `25BAG201T/25BAG201P`, theory subject's name, theory + CE + practical marks combined.
- `SUBn_STATUS` of a joined subject = joined percentage (total ÷ max × 100).
- Joined subjects: `GRADE` from the joined percentage on the ERP scale (O ≥ 90, A+ ≥ 85, A ≥ 80, B+ ≥ 70, B ≥ 60, C ≥ 50, P ≥ 40, else F);
  `GRADE_POINTS`, `CREDIT`, `CREDIT_POINTS` = theory + practical added up (e.g. 6 + 7 = 13, 2 + 1 = 3, 12 + 7 = 19), so the ERP totals still match.
- Theory-only / practical-only subjects are copied unchanged.
- Output has 11 subject groups (`SUB1`–`SUB11`, 219 columns). A warning is shown if a student has more than 11 subjects after joining.
- `REGN_NO`, `RROLL`, `ABC_ACCOUNT_ID` kept as text; `DOB`, `DOI` as `dd-mm-yyyy`; `PERCENT` with 2 decimals.
- Student totals (`TOT`, `TOT_MRKS`, `SGPA`, …) are copied from the ERP unchanged.

Student Excel/CSV files are git-ignored. Don't commit them.
