// MIS reports are built automatically after every run, from any terminal (reporters/mis-reporter.js).
// This script lists them, rebuilds one (e.g. after editing its runs.json "meta" or reason-rules.json),
// or builds the reports of a run that was killed before it could (terminal closed, process ended).
//
//   node scripts/mis-report.js                 list the SanityFlow runs, the Form 93 runs and the MIS campaigns
//   node scripts/mis-report.js <folder>        rebuild the reports of one run or campaign (folder name or path)
//   node scripts/mis-report.js --recover       build the reports of stopped runs now (otherwise the next run does it)
const fs = require("fs");
const path = require("path");
const { PROJECT, OUTPUT_DIR, STORES, storeOfDir, fwd, readJson } = require("../utils/mis/lib");
const { generate } = require("../utils/mis/generate");
const { finishSanityRun } = require("../utils/mis/sanity");
const { recoverPending } = require("../reporters/mis-reporter");

const misDir = path.join(OUTPUT_DIR, "MIS");
const arg = process.argv[2];

const listIn = (root) => (fs.existsSync(root) ? fs.readdirSync(root).filter((d) => fs.existsSync(path.join(root, d, "runs.json"))) : []);

async function main() {
  if (!arg) {
    for (const store of Object.values(STORES)) {
      const storeRuns = listIn(store.root);
      console.log(`${store.name} runs (${fwd(path.relative(PROJECT, store.root))}/): ${storeRuns.length ? "" : "none yet"}`);
      for (const d of storeRuns) {
        const tests = readJson(path.join(store.root, d, "run-0", "parsed.json")).tests;
        const n = (s) => tests.filter((t) => t.status === s).length;
        console.log(`  ${d}  ${tests.length} tests, ${n("Passed")} passed, ${n("Failed")} failed, ${n("Skipped")} not run`);
      }
    }
    const campaigns = listIn(misDir);
    console.log(`\nMIS campaigns (output excel/MIS/): ${campaigns.length ? "" : "none yet"}`);
    for (const d of campaigns) {
      const runs = readJson(path.join(misDir, d, "runs.json")).runs;
      console.log(`  ${d}  (${runs.length} run${runs.length === 1 ? "" : "s"}, last ${runs[runs.length - 1]?.started || "-"})`);
    }
    return;
  }
  if (arg === "--recover") {
    const n = await recoverPending();
    console.log(n ? `\nBuilt the reports of ${n} stopped run${n === 1 ? "" : "s"}.` : "No stopped runs waiting for reports (a run that is still going is left alone).");
    return;
  }
  const dir = fs.existsSync(arg) ? path.resolve(arg) : [...Object.values(STORES).map((s) => path.join(s.root, arg)), path.join(misDir, arg)].find((d) => fs.existsSync(d));
  if (!dir || !fs.existsSync(path.join(dir, "runs.json"))) throw new Error(`No run or MIS campaign named "${arg}"`);
  const lines = [];
  await generate(dir, { lines });
  if (storeOfDir(dir)) await finishSanityRun(dir, lines, { history: false });
}

main().catch((e) => { console.error(e.message); process.exit(1); });
