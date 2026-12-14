// Build the MIS reports of one campaign folder from its runs.json:
//   results.json                        every test with its result in every run, failure reason and likely cause
//   <base>_MIS_Report_<date>.html       the HTML MIS report (fixed design: mis-template.html)
//   <base>_Run_Summary_<date>.xlsx      Summary, Last run / Failures, Failure reasons (full run), All tests
//   <output>_Merged_Final.xlsx          the framework output workbook with the latest result of every test case
// A campaign = one full run plus the reruns of its failures (see reporters/mis-reporter.js).
const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const xlsx = require("xlsx");
const { PROJECT, readJson, writeJson, loadRules, classify } = require("./lib");

const RESULT_COLUMNS = [
  "TestResult", "ActualError", "Expected_Result", "Assertion", "ExecutedAt", "Token_Number",
  "Acknowledgement_Number", "Downloaded_PDF_Path", "Status", "Actual Message", "Actual Error message",
];

async function generate(campaignDir, { quiet = false, lines = null } = {}) {
  campaignDir = path.resolve(campaignDir);
  const log = (...a) => { if (lines) lines.push(a.join(" ")); if (!quiet) console.log(...a); };
  const cfg = readJson(path.join(campaignDir, "runs.json"));
  const meta = cfg.meta || {};
  const rules = loadRules(campaignDir);
  const runs = cfg.runs.map((r) => ({ ...r, data: readJson(path.join(campaignDir, r.parsed)) }));
  if (!runs.length) throw new Error("No runs recorded in runs.json");
  const N = runs.length;

  // ---------- 1. results ----------
  const rows = []; const byKey = {};
  runs.forEach((run, i) => {
    for (const t of run.data.tests) {
      let r = byKey[t.key];
      if (!r) {
        r = { key: t.key, id: t.id, spec: t.spec, specPath: t.specPath, block: t.block, title: t.title, expected: t.expected || "",
          login: t.block || "", customer: "",
          results: Array(N).fill(""), reasons: Array(N).fill(""), causes: Array(N).fill(""), wheres: Array(N).fill(""),
          actuals: Array(N).fill(""), evidence: Array(N).fill(""), durations: Array(N).fill(0), outputs: Array(N).fill(null) };
        byKey[t.key] = r; rows.push(r);
      }
      if (t.expected) r.expected = t.expected;
      r.results[i] = t.status;
      r.actuals[i] = t.actual || "";
      r.durations[i] = t.durationSec || 0;
      r.outputs[i] = t.outputExcel ? { file: t.outputExcel, row: t.excelRow } : null;
      if (t.status === "Failed") {
        const [cause, reason] = classify({ err: t.err, where: t.where }, rules);
        r.causes[i] = cause; r.reasons[i] = reason; r.wheres[i] = t.where || ""; r.evidence[i] = t.evidence || "";
      }
    }
  });
  const specOrder = [...new Set(rows.map((r) => r.spec))];
  rows.sort((a, b) => specOrder.indexOf(a.spec) - specOrder.indexOf(b.spec));
  // FINAL: Passed if the test passed in any run; otherwise the result of the latest run that included it.
  for (const r of rows) {
    const lastIn = r.results.map((x, i) => (x ? i : -1)).filter((i) => i >= 0).pop();
    r.final = r.results.includes("Passed") ? "Passed" : lastIn === undefined ? "Skipped" : r.results[lastIn];
    r.lastActual = lastIn === undefined ? "" : r.actuals[lastIn];
    if (r.final === "Skipped") { r.skipRun = lastIn ?? -1; r.skipNote = meta.skipNote || "Skipped"; }
  }
  const firstDay = runs[0].day || ""; const lastDay = runs[N - 1].day || "";
  const stamp = runs[N - 1].stamp || new Date().toISOString().slice(0, 10);
  const year = stamp.slice(0, 4);
  const metaOut = { ...meta, period: meta.period || (firstDay === lastDay ? `${firstDay} ${year}` : `${firstDay} – ${lastDay} ${year}`) };
  const runsOut = runs.map(({ data, ...r }) => r);
  writeJson(path.join(campaignDir, "results.json"), { meta: metaOut, runs: runsOut, rows });

  const base = meta.reportBase || "PAAM";
  const rel = (p) => path.relative(PROJECT, p).split(path.sep).join("/");

  // ---------- 2. HTML ----------
  const tpl = fs.readFileSync(path.join(__dirname, "mis-template.html"), "utf8");
  const slim = rows.map(({ wheres, durations, outputs, skipRun, actuals, ...r }) => r);
  const htmlPath = path.join(campaignDir, `${base}_MIS_Report_${stamp}.html`);
  const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
  fs.writeFileSync(htmlPath, tpl
    .replace("__TITLE__", () => esc(meta.pageTitle || meta.title || "Run and Rerun MIS"))
    .replace("__RESULTS__", () => JSON.stringify({ meta: metaOut, runs: runsOut, rows: slim }).replace(/</g, "\\u003c")));

  // ---------- 3. Summary workbook ----------
  const runName = (i) => runs[i].label || (i === 0 ? "Full run" : `Rerun ${i}`);
  const pct = (a, b) => (b ? `${((a / b) * 100).toFixed(1)}%` : "-");
  const colour = { Passed: "FFC6EFCE", Failed: "FFFFC7CE", Skipped: "FFEDEDED", PASS: "FFC6EFCE", FAIL: "FFFFC7CE" };
  const head = (ws) => {
    ws.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
    ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
    ws.getRow(1).alignment = { wrapText: true, vertical: "middle" };
    ws.views = [{ state: "frozen", ySplit: 1 }];
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columnCount } };
  };
  const fillCell = (cell, v) => { if (colour[v]) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: colour[v] } }; };
  const lastFail = (r) => { for (let i = N - 1; i >= 0; i--) if (r.results[i] === "Failed") return i; return -1; };

  const wb = new ExcelJS.Workbook();
  const s1 = wb.addWorksheet("Summary");
  s1.columns = [{ header: "Spec file", key: "spec", width: 34 }, { header: "In scope", key: "n", width: 9 },
    { header: "Full run passed", key: "p0", width: 10 }, { header: "Full run failed", key: "f0", width: 10 },
    { header: "Skipped", key: "s", width: 9 }, { header: "Full run pass %", key: "pct", width: 10 },
    ...Array.from({ length: N - 1 }, (_, k) => k + 1).flatMap((i) => [{ header: `${runName(i)} passed`, key: `p${i}`, width: 10 }, { header: `${runName(i)} failed`, key: `f${i}`, width: 10 }]),
    { header: "FINAL passed", key: "fp", width: 10 }, { header: "FINAL failed", key: "ff", width: 10 }, { header: "FINAL skipped", key: "fs", width: 10 }, { header: "FINAL pass % (of executed)", key: "fpct", width: 13 }];
  const sumRow = (label, list) => {
    const o = { spec: label, n: list.length, s: list.filter((r) => r.results[0] === "Skipped").length, fs: list.filter((r) => r.final === "Skipped").length };
    for (let i = 0; i < N; i++) { o[`p${i}`] = list.filter((r) => r.results[i] === "Passed").length; o[`f${i}`] = list.filter((r) => r.results[i] === "Failed").length; }
    o.pct = pct(o.p0, o.p0 + o.f0);
    o.fp = list.filter((r) => r.final === "Passed").length; o.ff = list.filter((r) => r.final === "Failed").length; o.fpct = pct(o.fp, o.fp + o.ff);
    return o;
  };
  const specNames = [...new Set(rows.map((r) => r.spec))];
  for (const sp of specNames) s1.addRow(sumRow(sp, rows.filter((r) => r.spec === sp)));
  s1.addRow(sumRow("TOTAL", rows)).font = { bold: true };
  head(s1); s1.getRow(1).height = 45;
  s1.addRow([]);
  const blockNames = [...new Set(rows.map((r) => `${r.spec} › ${r.block}`))];
  if (blockNames.length > 1) {
    s1.addRow(["By block (Excel Field)", "In scope", "Full run passed", "Full run failed", "FINAL passed", "FINAL failed", "FINAL pass %"]).font = { bold: true };
    for (const b of blockNames) {
      const o = sumRow(b, rows.filter((r) => `${r.spec} › ${r.block}` === b));
      s1.addRow([b, o.n, o.p0, o.f0, o.fp, o.ff, o.fpct]);
    }
    s1.addRow([]);
  }
  runs.forEach((r, i) => {
    const c = sumRow("", rows);
    s1.addRow([`${runName(i)}: ${r.scope || (i ? "the failures of the run before" : "all tests in scope")}, started ${r.started}, ${r.durationMin >= 60 ? (r.durationMin / 60).toFixed(1) + "h" : r.durationMin + " min"}, ${c[`p${i}`]} passed / ${c[`f${i}`]} failed. Command: ${r.log}`]);
  });
  s1.addRow(["FINAL = Passed if the test passed in any run; otherwise the result of the latest run that included it."]);
  s1.addRow(["Each test asserts the Excel \"Expected Error message\" of its row: PASS only when the actual result matches it."]);
  for (const line of meta.footer || []) s1.addRow([line]);

  const s2 = wb.addWorksheet(N > 1 ? `Last run (${runName(N - 1)})`.slice(0, 31) : "Failures");
  s2.columns = [{ header: "Test case", key: "id", width: 16 }, { header: "Spec file", key: "spec", width: 30 },
    { header: "Block (Field)", key: "block", width: 18 }, { header: "Result", key: "res", width: 10 },
    { header: "Expected", key: "expected", width: 40 }, { header: "Actual", key: "actual", width: 50 },
    { header: "Failure reason", key: "reason", width: 55 }, { header: "Likely cause", key: "cause", width: 14 },
    { header: "Code location", key: "where", width: 32 }, { header: "Evidence", key: "ev", width: 40 },
    { header: "Earlier failure reasons", key: "prev", width: 55 }, { header: "Title", key: "title", width: 60 }];
  for (const r of rows.filter((x) => (N > 1 ? x.results[N - 1] : x.results[0] === "Failed"))) {
    const i = N > 1 ? N - 1 : 0;
    const row = s2.addRow({ ...r, res: r.results[i], actual: r.actuals[i], reason: r.reasons[i], cause: r.causes[i], where: r.wheres[i], ev: r.evidence[i],
      prev: r.reasons.slice(0, i).map((x, k) => (x ? `${runName(k)}: ${x}` : "")).filter(Boolean).join("\n") });
    row.alignment = { wrapText: true, vertical: "top" }; fillCell(row.getCell("res"), r.results[i]);
  }
  head(s2);

  const s3 = wb.addWorksheet("Failure reasons (full run)");
  s3.columns = [{ header: "Failure reason (full run)", key: "reason", width: 60 }, { header: "Likely cause", key: "cause", width: 14 },
    { header: "Count", key: "n", width: 7 }, ...Array.from({ length: N - 1 }, (_, k) => ({ header: `Passed in rerun ${k + 1}`, key: `c${k + 1}`, width: 10 })),
    { header: "Still failing", key: "open", width: 9 }, { header: "Test cases", key: "ids", width: 90 }];
  const clearedIn = (r) => { for (let i = 1; i < N; i++) if (r.results[i] === "Passed") return i; return 0; };
  const g0 = {};
  for (const r of rows.filter((x) => x.results[0] === "Failed")) (g0[r.reasons[0]] ??= []).push(r);
  for (const [reason, list] of Object.entries(g0).sort((a, b) => b[1].length - a[1].length)) {
    const o = { reason, cause: list[0].causes[0], n: list.length, open: list.filter((r) => r.final === "Failed").length, ids: list.map((r) => r.id).join(", ") };
    for (let i = 1; i < N; i++) o[`c${i}`] = list.filter((r) => clearedIn(r) === i).length;
    s3.addRow(o).alignment = { wrapText: true, vertical: "top" };
  }
  s3.addRow({ reason: "TOTAL", n: rows.filter((x) => x.results[0] === "Failed").length }).font = { bold: true };
  head(s3);
  s3.addRow([]);
  s3.addRow(["Likely cause: UAT = environment/backend instability; App / Test data = the application and the Excel expectation disagree (an app defect or a wrong expected value); Test data = the Excel row is incomplete; Investigate = needs a look at the screenshot."]);

  const s4 = wb.addWorksheet("All tests");
  s4.columns = [{ header: "Test case", key: "id", width: 16 }, { header: "Spec file", key: "spec", width: 30 },
    { header: "Block (Field)", key: "block", width: 18 }, { header: "Title", key: "title", width: 55 }, { header: "Expected", key: "expected", width: 40 },
    ...Array.from({ length: N }, (_, i) => [{ header: `${runName(i)} (${runs[i].day})`, key: `r${i}`, width: 12 }, { header: `${runName(i)} failure reason`, key: `x${i}`, width: 45 }]).flat(),
    { header: "FINAL status", key: "final", width: 10 }, { header: "Latest actual result", key: "act", width: 50 }, { header: "Last failure / skip reason", key: "last", width: 50 }];
  for (const r of rows) {
    const o = { ...r, act: r.lastActual, last: r.final === "Skipped" ? r.skipNote : lastFail(r) >= 0 ? r.reasons[lastFail(r)] : "" };
    for (let i = 0; i < N; i++) { o[`r${i}`] = r.results[i]; o[`x${i}`] = r.reasons[i]; }
    const row = s4.addRow(o);
    for (let i = 0; i < N; i++) fillCell(row.getCell(`r${i}`), r.results[i]);
    fillCell(row.getCell("final"), r.final);
  }
  head(s4);
  const xlsxPath = path.join(campaignDir, `${base}_Run_Summary_${stamp}.xlsx`);
  await wb.xlsx.writeFile(xlsxPath);

  // ---------- 4. Merged framework output workbook ----------
  // Output workbooks of the same spec across runs: one file per run. For every Excel row, the result
  // columns come from the latest run that executed that row's test case; everything else from the newest copy.
  const families = {};
  runs.forEach((run, i) => (run.outputExcel || []).forEach((p) => {
    // X_Results_Run_2026-12-12_0243.xlsx / X_Results_Run_PPID123.xlsx / X_Results_Run.xlsx -> X_Results
    const name = path.basename(p).replace(/_Run(_[^.]*)?(?=\.xlsx$)/i, "");
    (families[name] ??= Array(N).fill(null))[i] = p;
  }));
  const merged = [];
  for (const [name, files] of Object.entries(families)) {
    const sheets = files.map((p) => {
      const f = p && path.join(campaignDir, p);
      if (!f || !fs.existsSync(f)) return null;
      const book = xlsx.readFile(f);
      return { sheetName: book.SheetNames[0], rows: xlsx.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { defval: "" }) };
    });
    const newest = [...sheets].reverse().find(Boolean);
    if (!newest) continue;
    const out = newest.rows.map((x) => ({ ...x }));
    const from = Array(N).fill(0);
    // Which run decided each Excel row: the latest run in which a test case of this family ran on that row.
    const decided = {};
    for (const r of rows) {
      for (let i = N - 1; i >= 0; i--) {
        const o = r.outputs[i];
        if (o && path.basename(o.file) === path.basename(files[i] || "") && r.results[i] && r.results[i] !== "Skipped") { decided[o.row] = i; break; }
      }
    }
    for (const [excelRow, i] of Object.entries(decided)) {
      const idx = +excelRow - 2; const src = sheets[i] && sheets[i].rows[idx];
      if (!src || !out[idx]) continue;
      for (const c of RESULT_COLUMNS) if (c in src) out[idx][c] = src[c];
      from[i]++;
    }
    const headers = [...new Set(out.flatMap((x) => Object.keys(x)))];
    const book = new ExcelJS.Workbook();
    const ws = book.addWorksheet(newest.sheetName || "Results");
    ws.columns = headers.map((h) => ({ header: h, key: h, width: Math.min(60, Math.max(10, h.length + 2)) }));
    const counts = {};
    for (const x of out) {
      const row = ws.addRow(x);
      const st = String(x.TestResult || "").trim();
      if (st) { fillCell(row.getCell("TestResult"), st); counts[st] = (counts[st] || 0) + 1; } else counts["(not run)"] = (counts["(not run)"] || 0) + 1;
    }
    head(ws);
    const outPath = path.join(campaignDir, `${name.replace(/\.xlsx$/i, "")}_Merged_Final.xlsx`);
    await book.xlsx.writeFile(outPath);
    merged.push({ out: outPath, counts, from });
  }

  // ---------- console summary ----------
  const c = sumRow("TOTAL", rows);
  log(`\n📊 MIS reports (${path.basename(campaignDir)})`);
  log("   HTML report :", rel(htmlPath));
  log("   Summary xlsx:", rel(xlsxPath));
  for (const m of merged) {
    log("   Merged Excel:", rel(m.out), JSON.stringify(m.counts));
  }
  log(`   In scope ${rows.length} | FINAL passed ${c.fp} | FINAL failed ${c.ff} | FINAL skipped ${c.fs} | final pass ${c.fpct}`);
  runs.forEach((r, i) => {
    const t = c[`p${i}`] + c[`f${i}`];
    log(`   ${runName(i)} (${r.started}) | ${t} executed | ${c[`p${i}`]} passed | ${c[`f${i}`]} failed | ${pct(c[`p${i}`], t)} | ${r.durationMin} min`);
  });
  // Rerun command for the open failures (written to rerun-failures.txt in the campaign folder).
  const open = rows.filter((r) => r.final === "Failed");
  const rerunFile = path.join(campaignDir, "rerun-failures.txt");
  if (open.length) {
    const ids = [...new Set(open.map((r) => r.id.replace(/\s*\(row \d+\)$/, "")))].map((x) => x.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"));
    const specs = [...new Set(open.map((r) => r.specPath || `tests/${r.spec}.spec.js`))];
    const grep = `\\b(?:${ids.join("|")})(?: \\(row \\d+\\))? - `;
    const cmd = `npx playwright test ${specs.map((s) => `"${s}"`).join(" ")} --grep "${grep}" --workers=1 --headed`;
    fs.writeFileSync(rerunFile, `${open.length} test cases still failing. Rerun only these ${meta.rerunNote || "(the run is added to this campaign as the next rerun)"}:\n\n${cmd}\n`);
    log(`   Still failing: ${open.length}. Rerun command: ${rel(rerunFile)}`);
  } else if (fs.existsSync(rerunFile)) fs.unlinkSync(rerunFile);
  return { htmlPath, xlsxPath, merged, rows };
}

module.exports = { generate };

if (require.main === module) {
  generate(process.argv[2] || ".").catch((e) => { console.error(e); process.exit(1); });
}
