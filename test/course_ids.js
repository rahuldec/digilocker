// Run: node test/course_ids.js  (checks the web and Python versions together)
const assert = require("assert"), path = require("path"), { execFileSync } = require("child_process");
const { courseId } = require("../public/converter.js");
const cases = [
  ["BACHELOR OF TECHNOLOGY(HONOURS)", "B.TECH"],
  ["BACHELOR OF COMPUTER APPLICATION (BCA)", "BCA"],
  ["BACHELOR OF COMPUTER APPLICATION (BCA) - ARTIFICIAL INTELLIGENCE & MACHINE LEARNING", "BCA"],
  ["MASTERS OF COMPUTER APPLICATION", "MCA"], ["MASTERS OF TECHNOLOGY", "M.TECH"],
  ["BACHELOR OF COMMERCE", "B.COM"], ["BACHELOR OF BUSINESS ADMINISTRATION", "BBA"],
  ["MASTER OF BUSINESS ADMINISTRATION", "MBA"], ["BACHELOR OF SCIENCE ( Data Science)", "BSC."],
  ["BACHELOR OF SCIENCE ( Nursing)", "B.SC."], ["BACHELOR OF PHARMACY", "B.PHARM"],
  ["MASTERS OF PHARMACY", "M.Pharma"], ["DIPLOMA IN PHARMACY", "D.PHARM"],
  ["BACHELOR OF SCIENCE AGRICULTURE", "B.SC AG"], ["MASTERS OF SCIENCE ( Microbiology)", "MSC MCB"],
  ["MASTERS OF SCIENCE ( AGRONOMY)", "MSC AG"], ["MASTERS OF SCIENCE(Plant Pathology)", "MSC PP"],
  ["PHD", "PH.D"],
  // short names as the ERP writes them
  ["B.SC. AGRICULTURE HONS.", "B.SC AG"], ["B. Tech (CSE)", "B.TECH"], ["M.Sc. Ag. (Agronomy)", "MSC AG"],
  // not in the list: must stay blank, never guessed
  ["B.SC. MICROBIOLOGY", ""], ["M.SC. AGRICULTURE", ""], ["POST BASIC B.SC. NURSING", ""], ["", ""],
];
const py = JSON.parse(execFileSync("python3", ["-c",
  "import sys,json;sys.path.insert(0,sys.argv[1]);from erp_to_digilocker import course_id;print(json.dumps([course_id(n) for n in json.loads(sys.argv[2])]))",
  path.join(__dirname, "../python"), JSON.stringify(cases.map(c => c[0]))]));
cases.forEach(([name, id], i) => {
  assert.strictEqual(courseId(name), id, "web: " + name);
  assert.strictEqual(py[i], id, "python: " + name);
});
console.log("ok", cases.length);
