// Run: node test/marks.js  (made-up student: NA marks, missing practical max, 12 subjects)
const assert = require("assert"), { convert } = require("../public/converter.js");
const head = ["REGN_NO", "CNAME", "COURSE_NAME"], row = ["1", "TEST", "BCA"];
const F = ["NM", "", "_TH_MAX", "_CE_MAX", "_PR_MAX", "_TH_MRKS", "_CE_MRKS", "_PR_MRKS", "_TOT", "_CREDIT", "_CREDIT_POINTS"];
const subs = [["A", "X1T", 50, 20, null, 26, 14, null, 40, 2, 10], ["A", "X1P", null, 0, 30, null, "NA", 19, 19, 1, 6],
  ["B", "X2T", 50, 20, null, 42, 18, null, 60, 2, 18], ["B", "X2P", null, 0, null, null, "NA", null, 27, 1, 10]];
for (let i = 3; i <= 12; i++) subs.push(["S" + i, "X" + i + "T", 50, 50, null, 30, 30, null, 60, 2, 12]);
subs.forEach((s, i) => F.forEach((f, k) => { head.push("SUB" + (i + 1) + f); row.push(s[k]); }));
const out = convert([head, row]), [h, r] = out.csv.trim().split("\r\n").map(l => l.split(","));
const get = c => r[h.indexOf(c)];
assert(!out.csv.includes("NaN"));
assert.deepStrictEqual([get("SUB1_CE_MRKS"), get("SUB1_TOT"), get("SUB1_STATUS")], ["14", "59", "59"]);
assert.deepStrictEqual([get("SUB2_TOT"), get("SUB2_STATUS")], ["87", ""]);
assert.deepStrictEqual([get("SUB1_GRADE"), get("SUB1_GRADE_POINTS"), get("SUB2_GRADE"), get("SUB2_GRADE_POINTS")], ["C", "5", "", ""]);
assert.strictEqual(get("SUB12"), "X12T");
assert.strictEqual(out.warnings.length, 2);
// University scale at each boundary: total out of 1000 -> grade, grade points.
[[900, "O", 10], [899, "A+", 9], [850, "A+", 9], [849, "A", 8], [800, "A", 8], [799, "B+", 7], [700, "B+", 7], [699, "B", 6],
  [600, "B", 6], [599, "C", 5], [500, "C", 5], [499, "P", 4], [400, "P", 4], [399, "F", 0], [0, "F", 0]].forEach(([tot, grade, gp]) => {
  const H = ["REGN_NO", "CNAME", "SUB1NM", "SUB1", "SUB1_TH_MAX", "SUB1_TOT", "SUB2NM", "SUB2", "SUB2_PR_MAX", "SUB2_TOT"];
  const [h1, r1] = convert([H, ["1", "T", "A", "X1T", 600, 0, "A", "X1P", 400, 0].map((v, i) =>
    i === 5 ? Math.min(tot, 600) : i === 9 ? Math.max(tot - 600, 0) : v)]).csv.trim().split("\r\n").map(l => l.split(","));
  assert.deepStrictEqual([r1[h1.indexOf("SUB1_GRADE")], r1[h1.indexOf("SUB1_GRADE_POINTS")]], [grade, String(gp)], tot);
});
console.log("ok marks");
