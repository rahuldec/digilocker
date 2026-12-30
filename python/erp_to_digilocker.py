"""
Convert an ERP "Digi Locker Report" Excel export into a DigiLocker upload CSV.

What it does
  - Joins each theory subject (code ending in T) with its practical (same code
    ending in P) into ONE subject: code "XXXT/XXXP", theory name, marks combined.
  - Joined subject: CREDIT and CREDIT_POINTS are theory + practical added up
    (keeps ERP SGPA); GRADE_POINTS = CREDIT_POINTS / CREDIT (e.g. 19/3 = 6.33);
    GRADE = letter for those grade points (O 10, A+ 9, A 8, B+ 7, B 6, C 5, P 4,
    else F). STATUS gets the joined percentage (e.g. 74, 77.5).
  - Theory-only or practical-only subjects are copied unchanged.
  - Writes 11 subject column groups (SUB1..SUB11), more only if a student needs them.
  - Keeps registration / roll / ABC numbers as text, dates as dd-mm-yyyy,
    PERCENT with 2 decimals, and whole numbers without ".0".
  - Fills a blank ACADEMIC_COURSE_ID from COURSE_NAME (see COURSE_IDS); a course
    not in the list stays blank and is reported.
  - Student-level totals (TOT, SGPA, etc.) are copied from the ERP as they are.

Usage
  python erp_to_digilocker.py "Digi Locker Report.xlsx"
  python erp_to_digilocker.py input.xlsx output.csv

Needs: Python 3 and openpyxl  (pip install openpyxl)
"""

import csv
import datetime
import os
import re
import sys

from openpyxl import load_workbook

OUT_SUBJECTS = 11  # SUB1..SUB11 at least; more columns only when a student needs them

STUDENT_COLS = [
    "ORG_NAME", "ORG_NAME_L", "ACADEMIC_COURSE_ID", "COURSE_NAME", "COURSE_NAME_L",
    "STREAM", "STREAM_L", "SESSION", "REGN_NO", "RROLL", "CNAME", "GENDER", "DOB",
    "FNAME", "MNAME", "PHOTO", "MRKS_REC_STATUS", "RESULT", "YEAR", "CSV_MONTH",
    "MONTH", "DIVISION", "GRADE", "PERCENT", "DOI", "SEM", "EXAM_TYPE", "TOT",
    "TOT_MRKS", "TOT_CREDIT", "TOT_CREDIT_POINTS", "TOT_GRADE_POINTS",
    "GRAND_TOT_MAX", "GRAND_TOT_MRKS", "GRAND_TOT_CREDIT_POINTS", "CGPA", "REMARKS",
    "SGPA", "ABC_ACCOUNT_ID", "TERM_TYPE", "TOT_GRADE",
]
TAIL_COLS = ["AADHAR_NAME", "ADMISSION_YEAR"]

# Per-subject fields, in DigiLocker column order. "" = the code column (SUBn).
SUB_FIELDS = [
    "NM", "", "_TH_MAX", "_CE_MAX", "_PR_MAX", "_TH_MRKS", "_CE_MRKS", "_PR_MRKS",
    "_TOT", "_STATUS", "_GRADE", "_GRADE_POINTS", "_CREDIT", "_CREDIT_POINTS",
    "_REMARKS", "_CREDIT_ELIGIBILITY",
]
TEXT_ID_COLS = {"REGN_NO", "RROLL", "ABC_ACCOUNT_ID"}
DATE_COLS = {"DOB", "DOI"}
# ERP 10-point scale: (min grade points, grade).
GRADE_SCALE = [(10, "O"), (9, "A+"), (8, "A"), (7, "B+"), (6, "B"), (5, "C"), (4, "P")]
# Haridwar University course IDs: pattern on the course name (capitals, letters/digits only) and its ID.
COURSE_IDS = [
    ("^(BTECH|BACHELORS?OFTECHNOLOGY)", "B.TECH"),
    ("^(BCA|BACHELORS?OFCOMPUTERAPPLICATION)", "BCA"),
    ("^(MCA|MASTERS?OFCOMPUTERAPPLICATION)", "MCA"),
    ("^(MTECH|MASTERS?OFTECHNOLOGY)", "M.TECH"),
    ("^(BCOM|BACHELORS?OFCOMMERCE)", "B.COM"),
    ("^(BBA|BACHELORS?OFBUSINESSADMINISTRATION)", "BBA"),
    ("^(MBA|MASTERS?OFBUSINESSADMINISTRATION)", "MBA"),
    ("^(BSC|BACHELORS?OFSCIENCE).*DATASCIENCE", "BSC."),
    ("^(BSC|BACHELORS?OFSCIENCE).*NURSING", "B.SC."),
    ("^(BPHARM|BACHELORS?OFPHARMACY)", "B.PHARM"),
    ("^(MPHARM|MASTERS?OFPHARMACY)", "M.Pharma"),
    ("^(DPHARM|DIPLOMAINPHARMACY)", "D.PHARM"),
    ("^(BSC|BACHELORS?OFSCIENCE).*(AGRICULTURE|AG$)", "B.SC AG"),
    ("^(MSC|MASTERS?OFSCIENCE).*MICROBIOLOGY", "MSC MCB"),
    ("^(MSC|MASTERS?OFSCIENCE).*AGRONOMY", "MSC AG"),
    ("^(MSC|MASTERS?OFSCIENCE).*PLANTPATHOLOGY", "MSC PP"),
    ("^(PHD|DOCTOROFPHILOSOPHY)", "PH.D"),
]
MARK_FIELDS = ["_TH_MAX", "_CE_MAX", "_PR_MAX", "_TH_MRKS", "_CE_MRKS", "_PR_MRKS", "_TOT"]


def sub_col(n, field):
    return f"SUB{n}NM" if field == "NM" else f"SUB{n}{field}"


def fmt(value, col=""):
    """Turn a cell value into the text DigiLocker should get."""
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%d-%m-%Y")
    if col in DATE_COLS:
        return str(value).strip().replace("/", "-")
    if col == "PERCENT":
        try:
            return f"{float(value):.2f}"
        except ValueError:
            return str(value).strip()
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{round(value, 2):g}"
    return str(value).strip()


def num(text):
    """Number from a formatted cell; blank or text such as NA counts as 0."""
    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def course_id(name):
    key = re.sub(r"[^A-Z0-9]", "", name.upper())
    return next((cid for pattern, cid in COURSE_IDS if re.search(pattern, key)), "")


def grade_for(gp):
    return next((g for lo, g in GRADE_SCALE if gp >= lo), "F")


def num_text(x):
    return str(int(x)) if float(x).is_integer() else f"{round(x, 2):g}"


def read_subjects(row, n_subjects):
    subjects = []
    for n in range(1, n_subjects + 1):
        s = {f: fmt(row.get(sub_col(n, f))) for f in SUB_FIELDS}
        if s[""]:
            subjects.append(s)
    return subjects


def part_issues(s):
    """ERP data problems that would make the joined subject wrong."""
    issues = []
    if num(s["_TOT"]) > sum(num(s[f]) for f in ("_TH_MAX", "_CE_MAX", "_PR_MAX")):
        issues.append(f'{s[""]}: marks are more than the maximum marks in the ERP, so STATUS is left blank')
    for f in ("_CE_MRKS", "_TOT", "_CREDIT", "_CREDIT_POINTS"):
        if s[f] not in ("", "NA") and not re.fullmatch(r"[\d.]+", s[f]):
            issues.append(f'{s[""]}: "{s[f]}" in {f[1:]} counted as 0')
    return issues


def join(theory, practical):
    j = {f: "" for f in SUB_FIELDS}
    j["NM"] = theory["NM"]
    j[""] = f'{theory[""]}/{practical[""]}'
    j["_TH_MAX"] = theory["_TH_MAX"]
    j["_TH_MRKS"] = theory["_TH_MRKS"]
    j["_PR_MAX"] = practical["_PR_MAX"]
    j["_PR_MRKS"] = practical["_PR_MRKS"]
    j["_CE_MAX"] = num_text(num(theory["_CE_MAX"]) + num(practical["_CE_MAX"]))
    j["_CE_MRKS"] = num_text(num(theory["_CE_MRKS"]) + num(practical["_CE_MRKS"]))
    j["issues"] = part_issues(theory) + part_issues(practical)
    total = num(theory["_TOT"]) + num(practical["_TOT"])
    j["_TOT"] = num_text(total)
    max_total = sum(num(j[f]) for f in ("_TH_MAX", "_CE_MAX", "_PR_MAX"))
    if max_total and not any("maximum" in i for i in j["issues"]):
        j["_STATUS"] = num_text(round(total * 100 / max_total, 2))
    credit = num(theory["_CREDIT"]) + num(practical["_CREDIT"])
    credit_points = num(theory["_CREDIT_POINTS"]) + num(practical["_CREDIT_POINTS"])
    j["_CREDIT"] = num_text(credit)
    j["_CREDIT_POINTS"] = num_text(credit_points)
    if credit:
        gp = round(credit_points / credit, 2)
        j["_GRADE_POINTS"] = num_text(gp)
        j["_GRADE"] = grade_for(gp)
    return j


def merge_subjects(subjects):
    by_code = {s[""]: s for s in subjects}
    used, out = set(), []
    for s in subjects:
        code = s[""]
        if code in used:
            continue
        partner = None
        if code.endswith("T"):
            partner = by_code.get(code[:-1] + "P")
        elif code.endswith("P"):
            partner_t = by_code.get(code[:-1] + "T")
            if partner_t:  # practical listed before its theory
                s, partner = partner_t, s
        if partner and partner[""] not in used:
            out.append(join(s, partner))
            used.update({s[""], partner[""]})
        else:
            out.append(s)
            used.add(code)
    return out


def convert(in_path, out_path):
    ws = load_workbook(in_path, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows)]
    n_in = sum(1 for h in header if h.startswith("SUB") and h.endswith("NM"))

    problems, students, width, unknown, issues = [], [], OUT_SUBJECTS, set(), {}
    for values in rows:
        if not any(v not in (None, "") for v in values):
            continue
        row = dict(zip(header, values))
        out = {c: fmt(row.get(c), c) for c in STUDENT_COLS + TAIL_COLS}
        for c in TEXT_ID_COLS:
            v = row.get(c)
            if isinstance(v, (int, float)):
                out[c] = str(int(v))

        if not out["ACADEMIC_COURSE_ID"]:
            out["ACADEMIC_COURSE_ID"] = course_id(out["COURSE_NAME"])
            if not out["ACADEMIC_COURSE_ID"]:
                unknown.add(out["COURSE_NAME"])

        merged = merge_subjects(read_subjects(row, n_in))
        width = max(width, len(merged))
        for n, s in enumerate(merged, start=1):
            for f in SUB_FIELDS:
                out[sub_col(n, f)] = s[f]
            for issue in s.get("issues", []):
                issues[issue] = issues.get(issue, 0) + 1
        students.append(out)

    out_header = list(STUDENT_COLS)
    for n in range(1, width + 1):
        out_header += [sub_col(n, f) for f in SUB_FIELDS]
    out_header += TAIL_COLS
    with open(out_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(out_header)
        w.writerows([out.get(c, "") for c in out_header] for out in students)

    if width > OUT_SUBJECTS:
        problems.append(f"Some students have {width} subjects after joining, so columns up to SUB{width} "
                        f"were added (usual is SUB{OUT_SUBJECTS}). Check the DigiLocker portal accepts them.")
    problems += [f"{issue} ({n} students)." for issue, n in issues.items()]
    for name in sorted(unknown):
        problems.append(f'No course ID known for "{name}" - ACADEMIC_COURSE_ID left blank.')
    print(f"Done: {len(students)} students written to {out_path}")
    for p in problems:
        print("WARNING:", p)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(src)[0] + "_DigiLocker.csv"
    convert(src, dst)
