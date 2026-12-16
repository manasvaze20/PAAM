// Playwright reporter (playwright.config.js): after every run, from any terminal, record the run and build its reports.
//
// Where a run is stored:
//   specs in tests/SanityFlows/  ->  test-results-sanityflow/<yyyy-mm-dd_HH-MM>/   one folder per run (utils/mis/sanity.js)
//   Form 93 e-KYC / e-Sign specs ->  test-results/<yyyy-mm-dd_HH-MM>/              same reports, not SanityFlow
//   specs in tests/Assisted/     ->  test-results/Assisted/sanityflow/<yyyy-mm-dd_HH-MM>/   same reports, named Assisted_...
//   every other spec             ->  output excel/MIS/<spec>_<yyyy-mm-dd>/         one campaign per spec per day:
//                                    first run = full run, later runs = reruns
// A run that mixes them is split between them (STORES in utils/mis/lib.js).
//
// Campaign folder (output excel/MIS/<spec>_<date>/):
//   runs.json                         the runs of the campaign (first = full run, then reruns)
//   run-<k>/parsed.json               per-test results of run k (expected, actual, status, reason)
//   run-<k>/output-excel/             copy of the output workbook(s) the run wrote
//   run-<k>/evidence/                 screenshots of the failed tests
//   acknowledgements/                 acknowledgement PDFs
//   <base>_MIS_Report_<date>.html     HTML MIS report
//   <base>_Run_Summary_<date>.xlsx    run summary workbook
//   <output>_Merged_Final.xlsx        output workbook with the latest result of every test case
//   rerun-failures.txt                command to rerun only the open failures
//
// Stopped or killed runs: while a run is going, its results so far are kept in output excel/MIS/.pending/
// (evidence is copied as each test ends, because the next run wipes test-results/).
// Acknowledgement PDFs of a SanityFlow run are saved straight into its run folder: the reporter picks the folder
// when the run starts and passes it to the workers in PAAM_SANITY_RUN_DIR (utils/mis/lib.js ackPdfDir()). The Form 93
// e-KYC / e-Sign specs save the OTP pages the same way (PAAM_FORM93_RUN_DIR, otpPageDir()).
// Ctrl+C: the reports are built for the tests that finished. Run killed (terminal closed, process ended): the
// next run builds them first, or right away with: node scripts/Fullform/mis-report.js --recover
//
// Environment variables:
//   MIS_CAMPAIGN=<name>    use output excel/MIS/<name> as the campaign folder (not for SanityFlow runs)
//   MIS_NEW_CAMPAIGN=1     start a new campaign instead of adding this run to today's one
//   MIS_RUN_LABEL=<text>   name this run in the reports (default: Full run / Rerun k / SanityFlow run)
//   MIS_SCOPE=<text>       describe this run's scope in the reports
//   MIS_ENVIRONMENT=<text> environment shown in SanityFlow / Form 93 reports, e.g. "VT (<address>)" (default: UAT)
//   MIS_DISABLE=1          do not record this run
const fs = require("fs");
const path = require("path");
const {
  PROJECT, misDirOf, STORES, storeOfSpec, PENDING_DIR, strip, fwd, readJson, writeJson, stampOf, runStampOf, dayOf, startedOf,
} = require("../utils/Fullform/mis/lib");
const { generate } = require("../utils/Fullform/mis/generate");
const sanity = require("../utils/Fullform/mis/sanity");

const STATUS = { passed: "Passed", failed: "Failed", timedOut: "Failed", interrupted: "Skipped", skipped: "Skipped" };
const safe = (s) => String(s).replace(/[^\w.-]+/g, "_").replace(/^_+|_+$/g, "").slice(0, 80);
// Scratch folders the specs write in test-results/: emptied when a run starts, as Playwright did while its own output
// folder was test-results/ itself. The report folders next to them are kept.
const SCRATCH = ["error-screenshots", "screenshots", "run-state", "downloads"];
const isInside = (file, dir) => { const r = path.relative(path.resolve(dir), path.resolve(file)); return !!r && !r.startsWith("..") && !path.isAbsolute(r); };
const alive = (pid) => { try { process.kill(pid, 0); return true; } catch (e) { return e.code === "EPERM"; } };

/** Identity of a test: spec, describe blocks, Test_case_no, title. */
function describeTest(test) {
  const describes = [];
  let fileSuite = test.parent;
  for (; fileSuite && fileSuite.type === "describe"; fileSuite = fileSuite.parent) describes.unshift(fileSuite.title);
  // The spec file the test belongs to (not test.location, which can point at a shared helper)
  const specFile = (fileSuite && fileSuite.type === "file" && (fileSuite.location?.file || fileSuite.title)) || test.location.file;
  const spec = path.basename(specFile).replace(/\.spec\.[jt]s$/, "");
  const id = test.title.includes(" - ") ? test.title.split(" - ")[0].trim() : test.title;
  return {
    key: `${spec}|${describes.slice(1).join(" › ")}|${id}`,
    id,
    spec,
    specPath: fwd(path.relative(PROJECT, path.resolve(PROJECT, specFile))),
    line: test.location?.line || 0,
    suite: describes[0] || "",
    block: describes.length > 1 ? describes[describes.length - 1] : "",
    title: test.title.includes(" - ") ? test.title.split(" - ").slice(1).join(" - ") : test.title,
  };
}

class MisReporter {
  printsToStdio() {
    return false;
  }

  onBegin(config, suite) {
    this.started = new Date();
    this.args = process.argv.slice(2).filter((a) => a !== "test");
    this.off = process.env.MIS_DISABLE === "1" || this.args.includes("--list");
    // A run of only Assisted specs leaves the Fullform folders alone
    const onlyAssisted = suite.allTests().every((t) => storeOfSpec(describeTest(t).specPath) === STORES.assisted);
    if (!this.args.includes("--list") && !onlyAssisted) {
      for (const d of SCRATCH) {
        try { fs.rmSync(path.join(PROJECT, "test-results", "Fullform", d), { recursive: true, force: true }); } catch { /* a file is open: leave it */ }
      }
    }
    if (this.off) return;
    const project = config.projects[0] || {};
    this.headed = !!(project.use && project.use.headless === false);
    this.workers = config.workers;
    this.tests = new Map();
    // Earlier runs that were killed before their reports were built
    this.recovering = recoverPending().catch((e) => console.error(`⚠️ Could not build the reports of an earlier stopped run: ${e.stack || e.message}`));
    this.pending = path.join(PENDING_DIR, `${runStampOf(this.started)}_pid${process.pid}`);
    fs.mkdirSync(this.pending, { recursive: true });
    const planned = suite.allTests().map(describeTest);
    writeJson(path.join(this.pending, "planned.json"), planned);
    // Run folders, created now so the specs save the acknowledgement PDFs / OTP pages in them
    // (the workers start after onBegin and inherit these environment variables)
    this.dirs = {};
    for (const store of Object.values(STORES)) {
      delete process.env[store.env];
      if (!planned.some((t) => storeOfSpec(t.specPath) === store)) continue;
      const dir = sanity.runDirFor(store, runStampOf(this.started));
      fs.mkdirSync(store === STORES.sanity ? path.join(dir, "acknowledgements") : dir, { recursive: true });
      this.dirs[store.key] = dir;
      process.env[store.env] = dir;
    }
    this.save();
  }

  /** The run so far, so a killed run can still be reported (recoverPending). */
  save() {
    writeJson(path.join(this.pending, "journal.json"), {
      pid: process.pid, started: this.started.toISOString(), updated: new Date().toISOString(), dirs: this.dirs,
      headed: this.headed, workers: this.workers, args: this.args,
      env: Object.fromEntries(["MIS_CAMPAIGN", "MIS_NEW_CAMPAIGN", "MIS_RUN_LABEL", "MIS_SCOPE", "MIS_ENVIRONMENT"].filter((k) => process.env[k]).map((k) => [k, process.env[k]])),
      tests: [...this.tests.values()],
    });
  }

  onTestEnd(test, result) {
    if (this.off) return;
    const base = describeTest(test);
    const notes = {};
    for (const a of [...(test.annotations || []), ...(result.annotations || [])]) notes[a.type] = a.description;
    const err = result.error ? strip(result.error.message || result.error.value || "") : "";
    const status = STATUS[result.status] || "Skipped";
    const errLoc = result.error && result.error.location;
    const t = {
      ...base,
      status,
      durationSec: Math.round(result.duration / 100) / 10,
      startTime: result.startTime ? new Date(result.startTime).toISOString() : "",
      expected: notes.Expected || "",
      actual: notes.Actual || (status === "Failed" ? err.split("\n")[0] : result.status === "interrupted" ? "Run stopped while this test was running" : ""),
      err: status === "Failed" ? (notes.Assertion || err.split("\n").filter((l) => l.trim()).slice(0, 2).join(" ")) : "",
      where: errLoc ? `${fwd(path.relative(PROJECT, errLoc.file))}:${errLoc.line}` : "",
      outputWorkbook: notes.OutputWorkbook || "",
      excelRow: notes.ExcelRow ? +notes.ExcelRow : null,
      ack: notes.Acknowledgement || "",
      token: notes.Token || "",
      files: [],
      pdfFile: "",
    };
    try {
      // Evidence of a failed test, copied now: the next run wipes test-results/
      if (status === "Failed") {
        const errShots = path.join(PROJECT, "test-results", "Fullform", "error-screenshots");
        const tcNo = t.id.replace(/\s*\(row \d+\)$/, "");
        const files = [
          ...(result.attachments || []).filter((a) => a.path && !/trace|video/i.test(a.name)).map((a) => a.path),
          ...(fs.existsSync(errShots) ? fs.readdirSync(errShots).filter((f) => f.startsWith(`error-${tcNo}-`)).map((f) => path.join(errShots, f)) : []),
        ].filter((f) => fs.existsSync(f));
        if (files.length) {
          const dir = path.join(this.pending, "evidence", safe(`${t.block}_${t.id}`));
          fs.mkdirSync(dir, { recursive: true });
          t.files = files.map((f, n) => {
            const to = path.join(dir, `${n + 1}-${path.basename(f)}`);
            fs.copyFileSync(f, to);
            return to;
          });
        }
      }
      // Acknowledgement PDF: already in the run folder, or copied now (test-results/ is wiped by the next run)
      if (notes.PDF && fs.existsSync(notes.PDF) && Object.values(this.dirs).some((d) => isInside(notes.PDF, d))) {
        t.pdfFile = notes.PDF;
      } else if (notes.PDF && fs.existsSync(notes.PDF)) {
        const dir = path.join(this.pending, "acknowledgements");
        fs.mkdirSync(dir, { recursive: true });
        t.pdfFile = path.join(dir, path.basename(notes.PDF));
        fs.copyFileSync(notes.PDF, t.pdfFile);
      }
    } catch (e) {
      console.error(`⚠️ MIS: could not copy the evidence of ${t.id}: ${e.message}`);
    }
    this.tests.set(t.key, t);
    try { this.save(); } catch (e) { /* the in-memory results still make the reports at the end */ }
  }

  async onEnd(result) {
    if (this.off) return;
    await this.recovering;
    try {
      await finalize({
        started: this.started, ended: new Date(), dirs: this.dirs, headed: this.headed, workers: this.workers, args: this.args, env: process.env,
        planned: readJson(path.join(this.pending, "planned.json")), tests: [...this.tests.values()],
      }, result.status);
      fs.rmSync(this.pending, { recursive: true, force: true });
    } catch (e) {
      console.error(`⚠️ MIS report not generated: ${e.stack || e.message}\n   The run is kept in ${fwd(path.relative(PROJECT, this.pending))}; build it with: node scripts/Fullform/mis-report.js --recover`);
    }
  }
}

/** Build the reports of runs that were killed before their reports were built. Returns how many were recovered. */
async function recoverPending({ all = false } = {}) {
  if (!fs.existsSync(PENDING_DIR)) return 0;
  let n = 0;
  for (const d of fs.readdirSync(PENDING_DIR)) {
    const dir = path.join(PENDING_DIR, d);
    const jf = path.join(dir, "journal.json");
    if (!fs.existsSync(jf)) continue;
    let j;
    try { j = readJson(jf); } catch { continue; } // being written right now
    if (j.pid === process.pid || (!all && alive(j.pid))) continue; // still running
    const dirs = j.dirs || (j.sanityDir ? { sanity: j.sanityDir } : {});
    const plannedFile = path.join(dir, "planned.json");
    const planned = fs.existsSync(plannedFile) ? readJson(plannedFile) : [];
    if (j.tests.some((t) => t.status !== "Skipped")) {
      console.log(`\n🛠️ Building the reports of an earlier run that was stopped before it finished (started ${startedOf(new Date(j.started))}, ${j.tests.length} tests ended)`);
      await finalize({ started: new Date(j.started), ended: new Date(j.updated), dirs, headed: j.headed, workers: j.workers, args: j.args, env: j.env || {}, planned, tests: j.tests }, "interrupted");
      n++;
    } else Object.values(dirs).forEach(removeIfEmpty);
    fs.rmSync(dir, { recursive: true, force: true });
  }
  return n;
}

/** Record one run: SanityFlow and Form 93 tests into their own run folders, the rest into the spec's campaign. */
async function finalize(state, status) {
  const ended = new Map(state.tests.map((t) => [t.key, t]));
  // Tests in scope that never ended (run stopped) are shown as not run
  const all = state.planned.map((p) => ended.get(p.key) || { ...p, status: "Skipped", expected: "", actual: "", err: "", where: "", files: [] });
  for (const t of state.tests) if (!state.planned.some((p) => p.key === t.key)) all.push(t);
  if (!all.some((t) => t.status !== "Skipped")) return Object.values(state.dirs).forEach(removeIfEmpty); // nothing ran
  for (const store of Object.values(STORES)) {
    const tests = all.filter((t) => storeOfSpec(t.specPath) === store);
    if (tests.some((t) => t.status !== "Skipped")) await recordSanity(store, tests, state, status);
    else removeIfEmpty(state.dirs[store.key]);
  }
  const otherTests = all.filter((t) => !storeOfSpec(t.specPath));
  if (otherTests.some((t) => t.status !== "Skipped")) await recordCampaign(otherTests, state, status);
}

/** Copy the run's files into <dir>/run-<k>/ and write parsed.json; returns the runs.json entry. */
function writeRun(dir, k, tests, state, status, label) {
  const runDir = path.join(dir, `run-${k}`);
  fs.mkdirSync(runDir, { recursive: true });

  // Output workbooks written by this run (copied: the next run writes new ones)
  const books = [...new Set(tests.map((t) => t.outputWorkbook).filter((p) => p && fs.existsSync(p)))];
  const outRel = [];
  for (const b of books) {
    fs.mkdirSync(path.join(runDir, "output-excel"), { recursive: true });
    fs.copyFileSync(b, path.join(runDir, "output-excel", path.basename(b)));
    outRel.push(`run-${k}/output-excel/${path.basename(b)}`);
  }
  // Evidence and acknowledgement PDFs (already copied out of test-results/ when each test ended)
  let evidence = 0;
  const parsed = tests.map(({ files = [], pdfFile = "", outputWorkbook = "", ...t }) => {
    const o = { ...t, outputExcel: outputWorkbook ? path.basename(outputWorkbook) : "" };
    const have = files.filter((f) => fs.existsSync(f));
    if (have.length) {
      const evDir = path.join(runDir, "evidence", safe(`${t.block}_${t.id}`));
      fs.mkdirSync(evDir, { recursive: true });
      for (const f of have) fs.copyFileSync(f, path.join(evDir, path.basename(f)));
      o.evidence = fwd(path.relative(dir, evDir));
      evidence++;
    }
    if (pdfFile && fs.existsSync(pdfFile)) {
      // <dir>/acknowledgements/ (where a SanityFlow run saved them already)
      const ackDir = path.join(dir, "acknowledgements");
      let file = pdfFile;
      if (!isInside(pdfFile, ackDir)) {
        fs.mkdirSync(ackDir, { recursive: true });
        file = path.join(ackDir, path.basename(pdfFile));
        fs.copyFileSync(pdfFile, file);
      }
      o.pdf = fwd(path.relative(dir, file));
    }
    return o;
  });
  const durationMin = Math.round(((state.ended.getTime() - state.started.getTime()) / 60000) * 10) / 10;
  writeJson(path.join(runDir, "parsed.json"), { tests: parsed, durationMin, status });

  const ran = parsed.filter((t) => t.status !== "Skipped").length;
  const stopped = status !== "passed" && status !== "failed";
  return {
    tests: parsed,
    entry: {
      log: `npx playwright test ${state.args.join(" ")}`.trim(),
      started: startedOf(state.started),
      startedISO: state.started.toISOString(),
      day: dayOf(state.started),
      stamp: stampOf(state.started),
      durationMin,
      scope: state.env.MIS_SCOPE || (k === 0 ? `All ${parsed.length} test cases in scope` : `${parsed.length} test cases`),
      ...(state.env.MIS_RUN_LABEL || label ? { label: state.env.MIS_RUN_LABEL || label } : {}),
      ...(stopped ? { note: `Run stopped after ${ran} of ${parsed.length} test cases (${status})` } : {}),
      parsed: `run-${k}/parsed.json`,
      outputExcel: outRel,
      evidence: evidence ? `run-${k}/evidence/` : "",
    },
  };
}

function removeIfEmpty(dir) {
  const hasFiles = (d) => fs.readdirSync(d, { withFileTypes: true }).some((e) => !e.isDirectory() || hasFiles(path.join(d, e.name)));
  try { if (dir && fs.existsSync(dir) && !hasFiles(dir)) fs.rmSync(dir, { recursive: true, force: true }); } catch { /* leave it */ }
}

const executionOf = (state) => `Playwright, Chromium ${state.headed ? "headed" : "headless"}, ${state.workers} worker${state.workers > 1 ? "s" : ""}, started from the terminal`;
const counts = (tests) => ["Passed", "Failed", "Skipped"].map((s) => tests.filter((t) => t.status === s).length);

/** A run with its own folder: SanityFlow, or Form 93 e-KYC / e-Sign (same files, other folder and names). */
async function recordSanity(store, tests, state, status) {
  // The folder chosen when the run started (holds the acknowledgement PDFs / OTP pages already)
  const dir = state.dirs[store.key] || sanity.runDirFor(store, runStampOf(state.started));
  fs.mkdirSync(dir, { recursive: true });
  const { tests: parsed, entry } = writeRun(dir, 0, tests, state, status, `${store.name} run`);
  writeJson(path.join(dir, "runs.json"), { meta: sanity.runMeta(store, parsed, executionOf(state), state.env), runs: [entry] });
  writeJson(path.join(dir, "reason-rules.json"), store.rules || []); // rules for this run only (defaults: utils/mis/reason-rules.json)
  const [p, f, s] = counts(parsed);
  console.log(`\n📝 Recorded ${store.name} run in ${fwd(path.relative(PROJECT, dir))}: ${parsed.length} tests, ${p} passed, ${f} failed, ${s} not run, ${entry.durationMin} min`);
  const lines = [`Recorded ${store.name} run: ${parsed.length} tests, ${p} passed, ${f} failed, ${s} not run, ${entry.durationMin} min${entry.note ? ` (${entry.note})` : ""}`, `Command: ${entry.log}`];
  try {
    await generate(dir, { lines });
    await sanity.finishSanityRun(dir, lines);
  } catch (e) {
    sanity.note(store, `${store.name} reports for ${path.basename(dir)} could not be built: ${e.stack || e.message}`);
  }
}

async function recordCampaign(tests, state, status) {
  const specs = [...new Set(tests.map((t) => t.spec))];
  const name = state.env.MIS_CAMPAIGN || `${specs.length === 1 ? specs[0] : "Multi-spec"}_${stampOf(state.started)}`;
  const misDir = misDirOf(tests); // output excel/MCA/MIS/ for MCA specs, output excel/Fullform/MIS/ otherwise
  let dir = path.join(misDir, safe(name));
  if (state.env.MIS_NEW_CAMPAIGN === "1") {
    for (let k = 2; fs.existsSync(dir); k++) dir = path.join(misDir, `${safe(name)}_${k}`);
  }
  fs.mkdirSync(dir, { recursive: true });
  const runsPath = path.join(dir, "runs.json");
  const suites = [...new Set(tests.map((t) => t.suite).filter(Boolean))];
  const moduleTitle = suites.length === 1 ? suites[0] : specs.join(", ");
  const cfg = fs.existsSync(runsPath) ? readJson(runsPath) : {
    meta: {
      title: `${moduleTitle}: Run and Rerun MIS`,
      pageTitle: `${moduleTitle} - UAT MIS`,
      eyebrow: "NSDL PAAM · PAN application · UAT",
      environment: "UAT (172.19.75.207/paam)",
      scope: "",
      scopeShort: "test cases in scope",
      execution: "",
      skipNote: "Skipped (not selected, or the run was stopped before this test)",
      verdictNote: "",
      causeNote: "Each test asserts its Excel \"Expected Error message\".",
      reportBase: safe(specs.length === 1 ? specs[0] : "Multi-spec"),
      footer: [],
    },
    runs: [],
  };
  const k = cfg.runs.length;
  const { tests: parsed, entry } = writeRun(dir, k, tests, state, status);
  cfg.meta.execution = executionOf(state);
  if (k === 0 && !cfg.meta.scope) cfg.meta.scope = `${parsed.length} test cases of ${specs.map((s) => `${s}.spec.js`).join(", ")}`;
  cfg.runs.push(entry);
  writeJson(runsPath, cfg);
  const [p, f, s] = counts(parsed);
  console.log(`\n📝 Recorded ${k === 0 ? "full run" : `rerun ${k}`} in ${fwd(path.relative(PROJECT, dir))}: ${parsed.length} tests, ${p} passed, ${f} failed, ${s} skipped, ${entry.durationMin} min${entry.note ? ` (${entry.note})` : ""}`);
  await generate(dir);
}

module.exports = MisReporter;
module.exports.recoverPending = recoverPending;
module.exports.finalize = finalize;
