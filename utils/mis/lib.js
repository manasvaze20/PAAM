// Shared helpers for the MIS reporting layer (reporters/mis-reporter.js, scripts/mis-report.js).
const fs = require("fs");
const path = require("path");

const PROJECT = path.join(__dirname, "..", "..");
const OUTPUT_DIR = path.join(PROJECT, "output excel");
// SanityFlow runs (specs in tests/SanityFlows/): one folder per run, test-results-sanityflow/<yyyy-mm-dd_HH-MM>/
const SANITY_DIR = process.env.MIS_SANITY_DIR ? path.resolve(process.env.MIS_SANITY_DIR) : path.join(PROJECT, "test-results-sanityflow");
const SANITY_SPECS = process.env.MIS_SANITY_SPECS || "tests/SanityFlows/";
// Runs in progress (journal + evidence copied as each test ends): a run that is stopped or killed still gets its reports
const PENDING_DIR = process.env.MIS_PENDING_DIR ? path.resolve(process.env.MIS_PENDING_DIR) : path.join(OUTPUT_DIR, "MIS", ".pending");
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const strip = (s) => String(s ?? "").replace(/\x1b\[[0-9;]*m/g, "");
const fwd = (s) => String(s).split("\\").join("/");
const readJson = (p) => JSON.parse(fs.readFileSync(p, "utf8"));
const writeJson = (p, v) => fs.writeFileSync(p, JSON.stringify(v, null, 1));
const pad = (n) => String(n).padStart(2, "0");
const stampOf = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const runStampOf = (d) => `${stampOf(d)}_${pad(d.getHours())}-${pad(d.getMinutes())}`;
const timeOf = (d) => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
const dayOf = (d) => `${d.getDate()} ${MONTHS[d.getMonth()]}`;
const startedOf = (d) => `${dayOf(d)} ${d.getFullYear()}, ${timeOf(d)}`;

// Failure classification: campaign rules first, then the defaults. First match wins.
function loadRules(campaignDir) {
  const own = path.join(campaignDir, "reason-rules.json");
  const defaults = path.join(__dirname, "reason-rules.json");
  return [...(fs.existsSync(own) ? readJson(own) : []), ...readJson(defaults)];
}

function classify(f, rules) {
  if (!f) return ["Investigate", "Failure details not recorded"];
  const text = { err: f.err || "", where: f.where || "", loc: f.loc || "" };
  for (const r of rules) {
    const on = r.on || "err";
    const hay = on === "any" ? `${text.err}\n${text.where}\n${text.loc}` : text[on] || "";
    if (new RegExp(r.match, r.flags || "").test(hay)) return [r.cause, r.reason];
  }
  return ["Investigate", (f.err || "Unknown error").split("\n")[0].slice(0, 200)];
}

// The SanityFlow run folder of the current run: chosen by reporters/mis-reporter.js when the run starts and
// passed to the test workers in this environment variable.
const SANITY_RUN_ENV = "PAAM_SANITY_RUN_DIR";

// A folder of the current SanityFlow run, created when needed (test-results/downloads/<name>/ when the MIS reporter
// is off, e.g. MIS_DISABLE=1 or --reporter=...).
function runFolder(name) {
  const run = process.env[SANITY_RUN_ENV];
  const dir = run ? path.join(run, name) : path.join(PROJECT, "test-results", "downloads", name);
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

/** Folder the AckGen specs save the acknowledgement PDFs in: <SanityFlow run folder>/acknowledgements/ */
const ackPdfDir = () => runFolder("acknowledgements");
/** Folder the e-KYC / e-Sign specs save the OTP pages they reached in: <SanityFlow run folder>/otp-pages/ */
const otpPageDir = () => runFolder("otp-pages");

module.exports = { SANITY_RUN_ENV, ackPdfDir, otpPageDir, PROJECT, OUTPUT_DIR, SANITY_DIR, SANITY_SPECS, PENDING_DIR, strip, fwd, readJson, writeJson, stampOf, runStampOf, timeOf, dayOf, startedOf, loadRules, classify };
