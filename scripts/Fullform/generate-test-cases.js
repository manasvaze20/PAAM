// Writes the test-case blocks of each data-driven spec from its mapped Excel workbook.
//
// A spec opts in with a marked section inside its suite:
//   // <generated-test-cases>
//   ...one test.describe per Excel "Field", one test per row...
//   // </generated-test-cases>
// The workbook is the one the spec reads (INPUT_EXCEL_FILE / DEFAULT_EXCEL_FILE).
// Fields the spec ignores (REMOVED_49AA_FIELDS) are left out.
//
// Usage:
//   node scripts/Fullform/generate-test-cases.js            update every spec that has the markers
//   node scripts/Fullform/generate-test-cases.js <spec...>  update only these specs
//   node scripts/Fullform/generate-test-cases.js --check    report specs that no longer match their workbook (exit 1), change nothing
const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");

const ROOT = path.join(__dirname, "..", "..");
const START = "// <generated-test-cases>";
const END = "// </generated-test-cases>";
const args = process.argv.slice(2);
const check = args.includes("--check");
const only = args.filter((a) => !a.startsWith("--")).map((a) => path.resolve(a));

const clean = (v) => String(v ?? "").replace(/\s+/g, " ").trim();
const q = (v) => JSON.stringify(clean(v));

function workbookOf(src) {
  const m = src.match(/(?:DEFAULT_EXCEL_FILE|INPUT_EXCEL_FILE)\s*=\s*\n?\s*["'`](\.\/testdata\/[^"'`]+\.xlsx)["'`]/);
  return m ? m[1] : null;
}

function removedFieldsOf(src) {
  const m = src.match(/REMOVED_49AA_FIELDS\s*=\s*new Set\(\[([\s\S]*?)\]\)/);
  if (!m) return new Set();
  return new Set([...m[1].matchAll(/["'`]([^"'`]+)["'`]/g)].map((x) => x[1].trim()));
}

function build(specPath, src) {
  const rel = workbookOf(src);
  if (!rel) throw new Error(`${path.basename(specPath)}: cannot find INPUT_EXCEL_FILE / DEFAULT_EXCEL_FILE`);
  const file = path.join(ROOT, rel);
  const wb = xlsx.readFile(file);
  // Same reading as ExcelTestDataManager.loadTestData (first sheet), so row positions match.
  const rows = xlsx.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
  const removed = removedFieldsOf(src);
  const idCount = {};
  rows.forEach((r) => { const id = clean(r.Test_case_no); idCount[id] = (idCount[id] || 0) + 1; });

  const blocks = new Map();
  rows.forEach((r, i) => {
    const field = clean(r.Field) || "Other";
    if (removed.has(String(r.Field ?? "").trim())) return;
    const id = clean(r.Test_case_no);
    if (!id) return;
    if (!blocks.has(field)) blocks.set(field, []);
    const expectedKey = Object.keys(r).find((k) => /^expected/i.test(k.trim()));
    const repeated = idCount[id] > 1;
    const opts = repeated ? `, { row: ${i + 2} }` : "";
    const title = `${id}${repeated ? ` (row ${i + 2})` : ""} - ${clean(r.Scenario) || field}`;
    blocks.get(field).push([
      `if (selected(${q(id)}${opts})) test(${q(title)}, async ({ page }) => {`,
      `  const result = await runTestCase(page, ${q(id)}${opts});`,
      `  expect(result).toHaveExpectedResult(${q(expectedKey ? r[expectedKey] : "")});`,
      `});`,
    ]);
  });

  const dupes = Object.entries(idCount).filter(([id, n]) => id && n > 1).map(([id, n]) => `${id} x${n}`);
  const lines = [
    START,
    `// Source: ${rel.replace(/^\.\//, "")} (${rows.length} rows, ${blocks.size} blocks).`,
    "// Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js",
  ];
  if (dupes.length) lines.push(`// Test_case_no repeated in the workbook (told apart by Excel row): ${dupes.join(", ")}`);
  for (const [field, tests] of blocks) {
    lines.push("", `test.describe(${JSON.stringify(field)}, () => {`);
    tests.forEach((t, k) => { if (k) lines.push(""); lines.push(...t.map((l) => `  ${l}`)); });
    lines.push("});");
  }
  lines.push(END);
  return { text: lines.join("\n"), rel, count: [...blocks.values()].reduce((a, b) => a + b.length, 0), blocks: blocks.size, dupes };
}

let stale = 0;
const walk = (d) => fs.readdirSync(d, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(d, e.name)) : e.name.endsWith(".spec.js") ? [path.join(d, e.name)] : []));
const specs = walk(path.join(ROOT, "tests"));
for (const spec of specs) {
  if (only.length && !only.includes(path.resolve(spec))) continue;
  const src = fs.readFileSync(spec, "utf8");
  const a = src.indexOf(START);
  const b = src.indexOf(END);
  if (a < 0 || b < 0) continue;
  const indent = src.slice(src.lastIndexOf("\n", a) + 1, a);
  const out = build(spec, src);
  const text = out.text.split("\n").map((l, i) => (i === 0 || !l ? l : indent + l)).join(src.includes("\r\n") ? "\r\n" : "\n"); // keep the spec's line endings
  const next = src.slice(0, a) + text + src.slice(b + END.length);
  const name = path.basename(spec);
  if (next === src) { console.log(`up to date  ${name}: ${out.count} test cases in ${out.blocks} blocks`); continue; }
  if (check) { stale++; console.log(`STALE       ${name}: workbook ${out.rel} has changed`); continue; }
  fs.writeFileSync(spec, next);
  console.log(`generated   ${name}: ${out.count} test cases in ${out.blocks} blocks from ${out.rel}${out.dupes.length ? ` (repeated ids: ${out.dupes.join(", ")})` : ""}`);
}
if (check && stale) process.exit(1);
