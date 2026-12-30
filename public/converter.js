/*
 * ERP "Digi Locker Report" -> DigiLocker upload CSV.
 *
 * Pure conversion logic, used by index.html in the browser and by the tests in Node.
 * Same rules as python/erp_to_digilocker.py:
 *   - Theory (code ending T) + practical (same code ending P) become ONE subject:
 *     code "XXXT/XXXP", theory name, marks combined, STATUS = joined percentage.
 *   - Joined subject: CREDIT, CREDIT_POINTS = theory + practical added up;
 *     GRADE_POINTS = CREDIT_POINTS / CREDIT; GRADE = letter for those grade points.
 *   - A blank ACADEMIC_COURSE_ID is filled from COURSE_NAME (see COURSE_IDS); unknown course = blank + warning.
 *   - Theory-only / practical-only subjects are copied unchanged.
 *   - Output has 11 subject groups (SUB1..SUB11, 219 columns), more only if a student needs them.
 *   - IDs stay text, DOB/DOI as dd-mm-yyyy, PERCENT with 2 decimals.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.DigiConverter = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var OUT_SUBJECTS = 11; // at least; more columns only when a student needs them

  var STUDENT_COLS = [
    "ORG_NAME", "ORG_NAME_L", "ACADEMIC_COURSE_ID", "COURSE_NAME", "COURSE_NAME_L",
    "STREAM", "STREAM_L", "SESSION", "REGN_NO", "RROLL", "CNAME", "GENDER", "DOB",
    "FNAME", "MNAME", "PHOTO", "MRKS_REC_STATUS", "RESULT", "YEAR", "CSV_MONTH",
    "MONTH", "DIVISION", "GRADE", "PERCENT", "DOI", "SEM", "EXAM_TYPE", "TOT",
    "TOT_MRKS", "TOT_CREDIT", "TOT_CREDIT_POINTS", "TOT_GRADE_POINTS",
    "GRAND_TOT_MAX", "GRAND_TOT_MRKS", "GRAND_TOT_CREDIT_POINTS", "CGPA", "REMARKS",
    "SGPA", "ABC_ACCOUNT_ID", "TERM_TYPE", "TOT_GRADE"
  ];
  var TAIL_COLS = ["AADHAR_NAME", "ADMISSION_YEAR"];
  var SUB_FIELDS = [
    "NM", "", "_TH_MAX", "_CE_MAX", "_PR_MAX", "_TH_MRKS", "_CE_MRKS", "_PR_MRKS",
    "_TOT", "_STATUS", "_GRADE", "_GRADE_POINTS", "_CREDIT", "_CREDIT_POINTS",
    "_REMARKS", "_CREDIT_ELIGIBILITY"
  ];
  var DATE_COLS = { DOB: 1, DOI: 1 };

  // ERP 10-point scale: [min grade points, grade].
  var GRADE_SCALE = [[10, "O"], [9, "A+"], [8, "A"], [7, "B+"], [6, "B"], [5, "C"], [4, "P"]];
  // Haridwar University course IDs: pattern on the course name (capitals, letters/digits only) and its ID.
  var COURSE_IDS = [
    ["^(BTECH|BACHELORS?OFTECHNOLOGY)", "B.TECH"],
    ["^(BCA|BACHELORS?OFCOMPUTERAPPLICATION)", "BCA"],
    ["^(MCA|MASTERS?OFCOMPUTERAPPLICATION)", "MCA"],
    ["^(MTECH|MASTERS?OFTECHNOLOGY)", "M.TECH"],
    ["^(BCOM|BACHELORS?OFCOMMERCE)", "B.COM"],
    ["^(BBA|BACHELORS?OFBUSINESSADMINISTRATION)", "BBA"],
    ["^(MBA|MASTERS?OFBUSINESSADMINISTRATION)", "MBA"],
    ["^(BSC|BACHELORS?OFSCIENCE).*DATASCIENCE", "BSC."],
    ["^(BSC|BACHELORS?OFSCIENCE).*NURSING", "B.SC."],
    ["^(BPHARM|BACHELORS?OFPHARMACY)", "B.PHARM"],
    ["^(MPHARM|MASTERS?OFPHARMACY)", "M.Pharma"],
    ["^(DPHARM|DIPLOMAINPHARMACY)", "D.PHARM"],
    ["^(BSC|BACHELORS?OFSCIENCE).*(AGRICULTURE|AG$)", "B.SC AG"],
    ["^(MSC|MASTERS?OFSCIENCE).*MICROBIOLOGY", "MSC MCB"],
    ["^(MSC|MASTERS?OFSCIENCE).*AGRONOMY", "MSC AG"],
    ["^(MSC|MASTERS?OFSCIENCE).*PLANTPATHOLOGY", "MSC PP"],
    ["^(PHD|DOCTOROFPHILOSOPHY)", "PH.D"]
  ];
  function courseId(name) {
    var key = name.toUpperCase().replace(/[^A-Z0-9]/g, "");
    for (var i = 0; i < COURSE_IDS.length; i++) if (new RegExp(COURSE_IDS[i][0]).test(key)) return COURSE_IDS[i][1];
    return "";
  }

  function gradeFor(gp) {
    for (var i = 0; i < GRADE_SCALE.length; i++) if (gp >= GRADE_SCALE[i][0]) return GRADE_SCALE[i][1];
    return "F";
  }

  function subCol(n, f) { return f === "NM" ? "SUB" + n + "NM" : "SUB" + n + f; }

  function pad2(n) { return (n < 10 ? "0" : "") + n; }

  function numText(x) {
    if (Number.isInteger(x)) return String(x);
    return String(Math.round(x * 100) / 100);
  }

  // dateFromSerial(serial) -> {y, m, d}; supplied by the caller (SheetJS in the browser).
  function fmt(value, col, dateFromSerial) {
    if (value === null || value === undefined) return "";
    if (value instanceof Date) {
      return pad2(value.getDate()) + "-" + pad2(value.getMonth() + 1) + "-" + value.getFullYear();
    }
    if (DATE_COLS[col]) {
      if (typeof value === "number" && dateFromSerial) {
        var p = dateFromSerial(value);
        return pad2(p.d) + "-" + pad2(p.m) + "-" + p.y;
      }
      return String(value).trim().replace(/\//g, "-");
    }
    if (col === "PERCENT") {
      var f = parseFloat(value);
      return isNaN(f) ? String(value).trim() : f.toFixed(2);
    }
    if (typeof value === "number") return numText(value);
    return String(value).trim();
  }

  // Blank or text such as NA counts as 0.
  function num(t) { return Number(t) || 0; }

  // ERP data problems that would make the joined subject wrong.
  function partIssues(s) {
    var issues = [];
    if (num(s._TOT) > num(s._TH_MAX) + num(s._CE_MAX) + num(s._PR_MAX)) {
      issues.push(s[""] + ": marks are more than the maximum marks in the ERP, so STATUS is left blank");
    }
    ["_CE_MRKS", "_TOT", "_CREDIT", "_CREDIT_POINTS"].forEach(function (f) {
      if (s[f] !== "" && s[f] !== "NA" && !/^[\d.]+$/.test(s[f])) {
        issues.push(s[""] + ': "' + s[f] + '" in ' + f.slice(1) + " counted as 0");
      }
    });
    return issues;
  }

  function readSubjects(row, nIn) {
    var out = [];
    for (var n = 1; n <= nIn; n++) {
      var s = {};
      SUB_FIELDS.forEach(function (f) { s[f] = fmt(row[subCol(n, f)], ""); });
      if (s[""]) out.push(s);
    }
    return out;
  }

  function join(t, p) {
    var j = {};
    SUB_FIELDS.forEach(function (f) { j[f] = ""; });
    j.NM = t.NM;
    j[""] = t[""] + "/" + p[""];
    j._TH_MAX = t._TH_MAX;
    j._TH_MRKS = t._TH_MRKS;
    j._PR_MAX = p._PR_MAX;
    j._PR_MRKS = p._PR_MRKS;
    j._CE_MAX = numText(num(t._CE_MAX) + num(p._CE_MAX));
    j._CE_MRKS = numText(num(t._CE_MRKS) + num(p._CE_MRKS));
    j.issues = partIssues(t).concat(partIssues(p));
    var total = num(t._TOT) + num(p._TOT);
    j._TOT = numText(total);
    var maxTotal = num(j._TH_MAX) + num(j._CE_MAX) + num(j._PR_MAX);
    var badMax = j.issues.some(function (i) { return i.indexOf("maximum") !== -1; });
    if (maxTotal && !badMax) j._STATUS = numText(Math.round(total * 100 / maxTotal * 100) / 100);
    var credit = num(t._CREDIT) + num(p._CREDIT);
    var creditPoints = num(t._CREDIT_POINTS) + num(p._CREDIT_POINTS);
    j._CREDIT = numText(credit);
    j._CREDIT_POINTS = numText(creditPoints);
    if (credit) {
      var gp = Math.round(creditPoints / credit * 100) / 100;
      j._GRADE_POINTS = numText(gp);
      j._GRADE = gradeFor(gp);
    }
    return j;
  }

  function mergeSubjects(subjects) {
    var byCode = {}, used = {}, out = [];
    subjects.forEach(function (s) { byCode[s[""]] = s; });
    subjects.forEach(function (s) {
      var code = s[""];
      if (used[code]) return;
      var partner = null, base = code.slice(0, -1);
      if (code.slice(-1) === "T") {
        partner = byCode[base + "P"] || null;
      } else if (code.slice(-1) === "P" && byCode[base + "T"]) {
        partner = s; s = byCode[base + "T"];
      }
      if (partner && !used[partner[""]]) {
        out.push(join(s, partner));
        used[s[""]] = used[partner[""]] = 1;
      } else {
        out.push(s);
        used[code] = 1;
      }
    });
    return out;
  }

  function outputHeader(width) {
    var h = STUDENT_COLS.slice();
    for (var n = 1; n <= width; n++) {
      SUB_FIELDS.forEach(function (f) { h.push(subCol(n, f)); });
    }
    return h.concat(TAIL_COLS);
  }

  function csvCell(v) {
    return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
  }

  /**
   * rows: array of arrays, first row = ERP header (as from SheetJS sheet_to_json header:1).
   * Returns { csv, students, warnings }.
   */
  function convert(rows, dateFromSerial) {
    var header = rows[0].map(function (h) { return h == null ? "" : String(h).trim(); });
    var nIn = header.filter(function (h) { return /^SUB\d+NM$/.test(h); }).length;
    var warnings = [], students = [], width = OUT_SUBJECTS, unknown = {}, issues = {};

    var missing = ["REGN_NO", "CNAME", "SUB1", "SUB1NM"].filter(function (c) {
      return header.indexOf(c) === -1;
    });
    if (missing.length) {
      throw new Error("This doesn't look like the ERP Digi Locker Report. Missing columns: " + missing.join(", "));
    }

    for (var r = 1; r < rows.length; r++) {
      var vals = rows[r] || [];
      if (!vals.some(function (v) { return v !== null && v !== undefined && v !== ""; })) continue;
      var row = {};
      header.forEach(function (h, i) { row[h] = vals[i]; });

      var out = {};
      STUDENT_COLS.concat(TAIL_COLS).forEach(function (c) { out[c] = fmt(row[c], c, dateFromSerial); });

      if (!out.ACADEMIC_COURSE_ID) {
        out.ACADEMIC_COURSE_ID = courseId(out.COURSE_NAME);
        if (!out.ACADEMIC_COURSE_ID) unknown[out.COURSE_NAME] = 1;
      }

      var merged = mergeSubjects(readSubjects(row, nIn));
      width = Math.max(width, merged.length);
      merged.forEach(function (s, i) {
        (s.issues || []).forEach(function (t) { issues[t] = (issues[t] || 0) + 1; });
        SUB_FIELDS.forEach(function (f) { out[subCol(i + 1, f)] = s[f]; });
      });

      students.push(out);
    }

    var outHeader = outputHeader(width);
    var lines = [outHeader.join(",")].concat(students.map(function (out) {
      return outHeader.map(function (c) { return csvCell(out[c] || ""); }).join(",");
    }));
    if (width > OUT_SUBJECTS) {
      warnings.push("Some students have " + width + " subjects after joining, so columns up to SUB" + width +
        " were added (usual is SUB" + OUT_SUBJECTS + "). Check the DigiLocker portal accepts them.");
    }
    Object.keys(issues).forEach(function (t) { warnings.push(t + " (" + issues[t] + " students)."); });
    Object.keys(unknown).sort().forEach(function (name) {
      warnings.push('No course ID known for "' + name + '". ACADEMIC_COURSE_ID left blank.');
    });
    return { csv: lines.join("\r\n") + "\r\n", students: students.length, warnings: warnings };
  }

  return { convert: convert, courseId: courseId };
});
