// Shared helpers for the MIS reporting layer (reporters/mis-reporter.js, scripts/mis-report.js).
const fs = require("fs");
const path = require("path");

const PROJECT = path.join(__dirname, "..", "..", "..");
const OUTPUT_DIR = path.join(PROJECT, "output excel", "Fullform");
// MCA specs (tests/MCA/) keep their MIS campaigns in output excel/MCA/MIS/; everything else in output excel/Fullform/MIS/.
const MCA_OUTPUT_DIR = path.join(PROJECT, "output excel", "MCA");
const MIS_DIRS = [path.join(OUTPUT_DIR, "MIS"), path.join(MCA_OUTPUT_DIR, "MIS")];
/** The MIS folder for a campaign of these tests (objects with specPath, the spec's path from the project folder). */
const misDirOf = (tests) =>
  path.join(tests.length && tests.every((t) => String(t.specPath || "").startsWith("tests/MCA/")) ? MCA_OUTPUT_DIR : OUTPUT_DIR, "MIS");
// SanityFlow runs (specs in tests/SanityFlows/): one folder per run, test-results-sanityflow/<yyyy-mm-dd_HH-MM>/
const SANITY_DIR = process.env.MIS_SANITY_DIR ? path.resolve(process.env.MIS_SANITY_DIR) : path.join(PROJECT, "test-results", "Fullform", "sanityflow");
const SANITY_SPECS = process.env.MIS_SANITY_SPECS || "tests/Fullform/SanityFlows/";
// Form 93 e-KYC / e-Sign specs: same reports, but not SanityFlow: test-results/<yyyy-mm-dd_HH-MM>/ (user request 2026-12-14).
// Playwright empties its output folder before every run, so playwright.config.js points it at test-results/artifacts/.
const RESULTS_DIR = process.env.MIS_RESULTS_DIR ? path.resolve(process.env.MIS_RESULTS_DIR) : path.join(PROJECT, "test-results", "Fullform");
const FORM93_SPECS = /\/AckGen-Fullform49AIndividual(EKYC|ESign)\.spec\.js$/;
// Where the runs with one folder per run are stored. env = variable that passes the run folder to the test workers.
const STORES = {
  sanity: { key: "sanity", root: SANITY_DIR, env: "PAAM_SANITY_RUN_DIR", name: "SanityFlow", file: "SanityFlow", log: "sanityflow" },
  form93: { key: "form93", root: RESULTS_DIR, env: "PAAM_FORM93_RUN_DIR", name: "Form 93", file: "Form93", log: "form93" },
  // Assisted module (tests/Assisted/): its own folder, environment and failure rules
  assisted: {
    key: "assisted", root: path.join(PROJECT, "test-results", "Assisted", "sanityflow"), env: "PAAM_ASSISTED_RUN_DIR", name: "Assisted", file: "Assisted", log: "assisted",
    environment: "Preprod (preprod.assisted-service.egov.proteantech.in)", eyebrow: "Protean Assisted Service · PAN application",
    rules: [
      { on: "err", match: "flow did not reach it: ENV: FRM051", cause: "Environment", reason: "Portal error FRM051 (ADV authentication) after the Aadhaar page: the rest of the flow was not tested" },
      { on: "err", match: "flow did not reach it: ENV", cause: "Environment", reason: "Portal error or no answer: the flow did not reach the expected result" },
      { on: "err", match: "OTP page not displayed", cause: "Investigate", reason: "The OTP page was not reached" },
    ],
  },
};
/** The store of a spec file (path from the project folder), or null: a campaign in output excel/MIS/. */
const storeOfSpec = (specPath = "") => (specPath.startsWith("tests/Assisted/") ? STORES.assisted : FORM93_SPECS.test(specPath) ? STORES.form93 : specPath.startsWith(SANITY_SPECS) ? STORES.sanity : null);
/** The store a run folder is in, or null. */
const storeOfDir = (dir) => Object.values(STORES).find((s) => path.resolve(path.dirname(dir)) === path.resolve(s.root)) || null;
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

// A folder of the current run, created when needed. The run folder is chosen by reporters/mis-reporter.js when the run
// starts and passed to the test workers in store.env (test-results/downloads/<name>/ when the MIS reporter is off,
// e.g. MIS_DISABLE=1 or --reporter=...).
function runFolder(name, store) {
  const run = process.env[store.env];
  const dir = run ? path.join(run, name) : path.join(PROJECT, "test-results", "Fullform", "downloads", name);
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

/** Folder the AckGen specs save the acknowledgement PDFs in: <SanityFlow run folder>/acknowledgements/ */
const ackPdfDir = () => runFolder("acknowledgements", STORES.sanity);
/** Folder the e-KYC / e-Sign specs save the OTP pages they reached in: test-results/<run>/otp-pages/ */
const otpPageDir = () => runFolder("otp-pages", STORES.form93);

module.exports = { STORES, storeOfSpec, storeOfDir, ackPdfDir, otpPageDir, PROJECT, OUTPUT_DIR, MIS_DIRS, misDirOf, RESULTS_DIR, PENDING_DIR, strip, fwd, readJson, writeJson, stampOf, runStampOf, timeOf, dayOf, startedOf, loadRules, classify };
