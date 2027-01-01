# ERP → DigiLocker CSV

Converts the ERP's **Digi Locker Report** Excel export into the CSV format the DigiLocker portal accepts.

## Web version (Vercel)

`public/index.html` + `public/converter.js` form a static site. Pick the Excel file, download the CSV.
Upload the CSV as downloaded. Don't open and save it in Excel: that turns 12-digit ABC IDs into `9.62388E+11`. To view the data, use **Download Excel copy**.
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
- Joined subjects: `CREDIT` and `CREDIT_POINTS` = theory + practical added up (2 + 1 = 3, 12 + 7 = 19), so SGPA matches the ERP;
  `GRADE_POINTS` = credit points ÷ credits (19 ÷ 3 = 6.33); `GRADE` = letter for those grade points (O 10, A+ 9, A 8, B+ 7, B 6, C 5, P 4, below 4 F).
- Theory-only / practical-only subjects are copied unchanged.
- Output has 11 subject groups (`SUB1`–`SUB11`, 219 columns). If a student has more than 11 after joining, extra `SUB12`… columns are added with a warning; no subject is dropped.
- `NA` marks count as 0. If a part's marks are more than its maximum in the ERP (maximum missing), `STATUS` stays blank with a warning.
- `REGN_NO`, `RROLL`, `ABC_ACCOUNT_ID` kept as text; `DOB`, `DOI` as `dd-mm-yyyy`; `PERCENT` with 2 decimals.
- `ACADEMIC_COURSE_ID`: if blank in the ERP, filled from `COURSE_NAME` using the Haridwar University list (`COURSE_IDS` in both converters).
  A course not in the list stays blank and a warning is shown. After editing the list, run `node test/course_ids.js`.
- Student totals (`TOT`, `TOT_MRKS`, `SGPA`, …) are copied from the ERP unchanged.

Student Excel/CSV files are git-ignored. Don't commit them.
