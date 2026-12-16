// SanityFlow storage (same layout as the BimaSugam framework's test-results-sanityflow/):
//
//   test-results-sanityflow/
//     history.csv                                one line per run: tests, passed, failed, minutes, failed IDs, log, report
//     sanityflow.log                             when each run's reports were built (or why they were not)
//     <yyyy-mm-dd_HH-MM>/                        one folder per run (a second run in the same minute gets -2, -3, ...)
//       runs.json, results.json, reason-rules.json
//       run-0/parsed.json                        per-test results
//       run-0/output-excel/                      copy of the output workbook(s) the run wrote
//       run-0/evidence/                          failure screenshots / error context
//       acknowledgements/                        the acknowledgement PDFs: the AckGen specs save them here during the run
//                                                (folder picked when the run starts, utils/mis/lib.js ackPdfDir())
//       sanityflow-uat-<stamp>.log               run log (one line per test, then the failure details)
//       SanityFlow_UAT_MIS_Report_<date>.html    HTML MIS report
//       SanityFlow_UAT_Run_Summary_<date>.xlsx   run summary workbook
//       SanityFlow_UAT_Output_<date>.xlsx        SanityFlow output Excel: one row per test + the output workbook rows per form
//       report-output.txt                        console summary of the report build
//       rerun-failures.txt                       command to rerun the failures (the rerun gets its own folder)
//
// Used by reporters/mis-reporter.js for every run of the specs in tests/SanityFlows/, started from any terminal.
// The Form 93 e-KYC / e-Sign specs get the same files in test-results/<yyyy-mm-dd_HH-MM>/, named Form93_... (STORES in
// utils/mis/lib.js), plus otp-pages/.
// MIS_ENVIRONMENT names the environment in the reports; its first word goes into the file names (default: UAT).
const fs = require("fs");
const os = require("os");
const path = require("path");
const xlsx = require("xlsx");
const ExcelJS = require("exceljs");
const { PROJECT, STORES, storeOfDir, fwd, readJson } = require("./lib");

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const pad = (n) => String(n).padStart(2, "0");
const when = (iso) => {
  const d = new Date(iso);
  return isNaN(d) ? "" : `${pad(d.getDate())} ${MONTHS[d.getMonth()]} ${d.getFullYear()}, ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
};
const fmtDur = (sec) => (sec < 60 ? `${sec.toFixed(1)}s` : sec < 3600 ? `${(sec / 60).toFixed(1)}m` : `${(sec / 3600).toFixed(1)}h`);
const formOf = (suite) => String(suite || "").replace(/\s*-\s*Acknowledgement generation\s*$/i, "").trim();

function note(store, msg) {
  const line = `[${new Date().toLocaleString()}] ${msg}`;
  console.log(line);
  fs.mkdirSync(store.root, { recursive: true });
  fs.appendFileSync(path.join(store.root, `${store.log}.log`), line + "\n");
}

/** A free run folder for this stamp (a second run in the same minute gets "-2", "-3", ...). */
function runDirFor(store, stamp) {
  let dir = path.join(store.root, stamp);
  for (let i = 2; fs.existsSync(dir); i += 1) dir = path.join(store.root, `${stamp}-${i}`);
  return dir;
}

/** runs.json meta of a run. */
function runMeta(store, tests, execution, env = process.env) {
  const environment = env.MIS_ENVIRONMENT || store.environment || "UAT (172.19.75.207/paam)";
  const envName = (environment.match(/^\w+/) || ["UAT"])[0];
  const stopsAtOtp = store !== STORES.sanity; // Form 93 e-KYC / e-Sign and Assisted
  const forms = [...new Set(tests.map((t) => formOf(t.suite)).filter(Boolean))];
  const perSpec = [...new Set(tests.map((t) => t.spec))].map((s) => `${s} ${tests.filter((t) => t.spec === s).length}`);
  return {
    title: `${store.name} Run: ${forms.join(", ") || "PAN acknowledgement generation"}`,
    pageTitle: `${store.name} ${envName} Run MIS`,
    eyebrow: `${store.eyebrow || "NSDL PAAM · PAN application"} · ${store.name} · ${envName}`,
    environment,
    scope: `${tests.length} ${store.name} test cases (${perSpec.join(", ")})`,
    scopeShort: `${store.name} test cases`,
    execution,
    skipNote: "Not run (the run was stopped before this test)",
    verdictNote: "",
    causeNote: `Each test asserts its Excel "Expected Error message" (${stopsAtOtp ? "OTP page reached, or the validation message shown" : "acknowledgement number generated"}).`,
    reportBase: `${store.file}_${envName}`,
    rerunNote: `(the rerun is stored in its own folder in ${fwd(path.relative(PROJECT, store.root)) || "."})`,
    footer: [],
  };
}

/** Run log in the style of Playwright's list reporter. */
function writeRunLog(runDir, run, tests, store, base) {
  const stamp = path.basename(runDir);
  const logPath = path.join(runDir, `${base.toLowerCase().replace(/_/g, "-")}-${stamp}.log`);
  const ran = tests.filter((t) => t.status !== "Skipped");
  const head = (t) => `${t.specPath}:${t.line || 0} › ${[t.suite, t.block].filter(Boolean).join(" › ")} › ${t.id} - ${t.title}`;
  const out = ["", `Command: ${run.log}`, `Started: ${run.started}`, "", `Running ${tests.length} tests`, ""];
  ran.forEach((t, i) => out.push(`  ${t.status === "Passed" ? "✓" : "✘"} ${String(i + 1).padStart(3)} ${head(t)} (${fmtDur(t.durationSec || 0)})`));
  const notRun = tests.filter((t) => t.status === "Skipped");
  if (notRun.length) out.push("", `  Not run (${notRun.length}): ${notRun.map((t) => t.id).join(", ")}`);
  const failed = ran.filter((t) => t.status === "Failed");
  if (failed.length) out.push("");
  failed.forEach((t, i) => {
    out.push(`  ${i + 1}) ${head(t)}`, `     Expected: ${t.expected}`, `     Actual  : ${t.actual}`);
    if (t.err && t.err !== t.actual) out.push(`     ${t.err}`);
    if (t.where) out.push(`     at ${t.where}`);
    out.push("");
  });
  const n = (s) => tests.filter((t) => t.status === s).length;
  out.push(`  ${n("Passed")} passed, ${n("Failed")} failed, ${n("Skipped")} not run (${run.durationMin} min)${run.note ? ` | ${run.note}` : ""}`, "");
  fs.writeFileSync(logPath, out.join("\n"));
  return logPath;
}

/** SanityFlow output Excel: sheet "SanityFlow" (one row per test) + one sheet per form with its output workbook rows. */
async function writeOutputExcel(runDir, store) {
  const cfg = readJson(path.join(runDir, "runs.json"));
  const run = cfg.runs[0];
  const tests = readJson(path.join(runDir, run.parsed)).tests;
  const res = readJson(path.join(runDir, "results.json"));
  const byKey = Object.fromEntries(res.rows.map((r) => [r.key, r]));
  const books = {};
  const book = (file) => {
    if (!file) return null;
    if (!(file in books)) {
      const f = path.join(runDir, "run-0", "output-excel", file);
      books[file] = null;
      if (fs.existsSync(f)) {
        const wb = xlsx.readFile(f);
        const all = xlsx.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "" });
        books[file] = { header: all[0] || [], rows: all.slice(1) };
      }
    }
    return books[file];
  };
  const user = os.userInfo().username;
  const STATUS = { Passed: "PASS", Failed: "FAIL", Skipped: "NOT RUN" };
  const lines = tests.map((t) => {
    const r = byKey[t.key] || { causes: [], reasons: [] };
    const b = book(t.outputExcel);
    const row = b && t.excelRow ? b.rows[t.excelRow - 2] || [] : [];
    const get = (name) => { const i = b ? b.header.indexOf(name) : -1; return i >= 0 ? row[i] : ""; };
    const failed = t.status === "Failed";
    return {
      t, row, b,
      id: t.id, form: formOf(t.suite), spec: path.basename(t.specPath || `${t.spec}.spec.js`), block: t.block, title: t.title,
      expected: t.expected, status: STATUS[t.status] || t.status,
      actual: t.status === "Skipped" ? cfg.meta.skipNote : t.actual,
      ack: t.ack || get("Acknowledgement_Number") || "", token: t.token || get("Token_Number") || "",
      pdf: t.pdf || "",
      cause: failed ? [r.causes[0], r.reasons[0], t.where].filter(Boolean).join(" | ") : "",
      date: t.status === "Skipped" ? "" : get("ExecutedAt") || when(t.startTime),
      by: t.status === "Skipped" ? "" : user,
      took: t.status === "Skipped" ? "" : `${Math.round(t.durationSec || 0)} sec`,
    };
  });

  const fills = { PASS: "FFC6EFCE", FAIL: "FFFFC7CE", "NOT RUN": "FFEDEDED" };
  const styleHeader = (ws) => {
    ws.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
    ws.views = [{ state: "frozen", ySplit: 1 }];
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columnCount } };
  };
  const paint = (cell) => { const f = fills[cell.value]; if (f) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: f } }; };

  const wb = new ExcelJS.Workbook();
  const s1 = wb.addWorksheet(store.name);
  s1.columns = [
    ["Test case", "id", 14], ["Form", "form", 30], ["Spec file", "spec", 34], ["Category", "block", 10], ["Scenario", "title", 55],
    ["Expected result", "expected", 30], ["Status", "status", 9], ["Actual result", "actual", 55], ["Acknowledgement number", "ack", 18],
    ["Token number", "token", 13], ["Acknowledgement PDF", "pdf", 40], ["Likely cause | reason | where", "cause", 60],
    ["Execution date", "date", 22], ["Executed by", "by", 14], ["Execution time taken", "took", 12],
  ].map(([header, key, width]) => ({ header, key, width }));
  for (const l of lines) {
    const row = s1.addRow(l);
    paint(row.getCell("status"));
    row.alignment = { vertical: "top", wrapText: true };
    if (l.pdf) row.getCell("pdf").value = { text: path.basename(l.pdf), hyperlink: l.pdf.split("/").map(encodeURIComponent).join("/") };
  }
  styleHeader(s1);

  // One sheet per form: the rows of its output workbook that this run executed, as the framework wrote them
  const specs = [...new Set(lines.map((l) => l.t.spec))];
  for (const spec of specs) {
    const picked = lines.filter((l) => l.t.spec === spec && l.t.status !== "Skipped" && l.row.length);
    if (!picked.length) continue;
    const name = spec.replace(/^AckGen-Fullform_?/i, "").replace(/[\\/?*[\]:]/g, "").slice(0, 31) || "Output";
    const ws = wb.addWorksheet(name);
    ws.addRow(picked[0].b.header);
    for (const l of picked) ws.addRow(l.row);
    styleHeader(ws);
    const st = picked[0].b.header.indexOf("TestResult") + 1;
    if (st > 0) ws.eachRow((row, i) => { if (i > 1) paint(row.getCell(st)); });
    ws.columns.forEach((c) => { c.width = 18; });
  }

  const date = path.basename(runDir).slice(0, 10);
  const out = path.join(runDir, `${cfg.meta.reportBase || "SanityFlow_UAT"}_Output_${date}.xlsx`);
  await wb.xlsx.writeFile(out);
  const n = (s) => lines.filter((l) => l.status === s).length;
  return { out, text: `${store.name} output Excel: ${fwd(path.relative(PROJECT, out))} | ${lines.length} tests | PASS ${n("PASS")} FAIL ${n("FAIL")} NOT RUN ${n("NOT RUN")}` };
}

/**
 * After generate(): SanityFlow output Excel (replaces the merged copies of the output workbooks), run log,
 * report-output.txt and, unless rebuilding, one line in history.csv.
 */
async function finishSanityRun(runDir, reportLines, { history = true } = {}) {
  const cfg = readJson(path.join(runDir, "runs.json"));
  const store = storeOfDir(runDir) || STORES.sanity;
  const run = cfg.runs[0];
  const tests = readJson(path.join(runDir, run.parsed)).tests;
  const lines = [...reportLines];
  const logPath = writeRunLog(runDir, run, tests, store, cfg.meta.reportBase || `${store.file}_UAT`);
  try {
    const xl = await writeOutputExcel(runDir, store);
    for (const f of fs.readdirSync(runDir)) if (/_Merged_Final\.xlsx$/.test(f)) fs.unlinkSync(path.join(runDir, f));
    lines.push("", `(The merged copies of the output workbooks listed above are replaced by the ${store.name} output Excel.)`, xl.text);
    console.log(`   ${xl.text}`);
  } catch (e) {
    lines.push("", `${store.name} output Excel not built: ${e.stack || e.message}`);
    console.error(`⚠️ ${store.name} output Excel not built: ${e.message}`);
  }
  fs.writeFileSync(path.join(runDir, "report-output.txt"), lines.join("\n") + "\n");

  const count = (s) => tests.filter((t) => t.status === s).length;
  const html = fs.readdirSync(runDir).find((f) => f.endsWith(".html"));
  if (history) {
    const hist = path.join(store.root, "history.csv");
    if (!fs.existsSync(hist)) fs.writeFileSync(hist, "started,tests,passed,failed,skipped,minutes,failed tests,log,report\n");
    const failed = tests.filter((t) => t.status === "Failed").map((t) => t.id).join(" ");
    fs.appendFileSync(hist, [path.basename(runDir), tests.length, count("Passed"), count("Failed"), count("Skipped"), run.durationMin, failed,
      path.relative(PROJECT, logPath), html ? path.relative(PROJECT, path.join(runDir, html)) : ""].map((v) => (/[",]/.test(String(v)) ? `"${String(v).replace(/"/g, '""')}"` : v)).join(",") + "\n");
  }
  note(store, `${history ? "Reports built" : "Reports rebuilt"} for ${store.name} run ${path.basename(runDir)}: ${tests.length} tests, ${count("Passed")} passed, ${count("Failed")} failed, ${count("Skipped")} not run, ${run.durationMin} min${run.note ? ` (${run.note})` : ""}. ${fwd(path.relative(PROJECT, runDir))}`);
}

module.exports = { note, runDirFor, runMeta, finishSanityRun, formOf };
