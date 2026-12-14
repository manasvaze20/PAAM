// @ts-check
const { defineConfig } = require("@playwright/test");
const path = require("path");

// Same common env file as config/config.js (variables already set in the shell win).
require("dotenv").config({ path: path.join(__dirname, "config", ".env"), quiet: true });

module.exports = defineConfig({
  testDir: "./tests",
  // Playwright empties this folder before every run. Not test-results/ itself: the Form 93 reports are kept there.
  outputDir: "./test-results/artifacts",
  timeout: 30 * 60 * 1000, // 30 minutes per test case (full PAN flow incl. payment)
  expect: {
    timeout: 40 * 1000,
  },
  // list: console progress · html: playwright-report/ · mis-reporter: MIS HTML report,
  // run summary and merged output Excel in "output excel/MIS/<spec>_<date>/" after every run.
  // A --reporter option on the command line replaces these; add ./reporters/mis-reporter.js to it to keep the MIS.
  reporter: [["list"], ["html", { open: "never" }], ["./reporters/mis-reporter.js"]],
  use: {
    browserName: "chromium",
    // Fullform (PAAM) URL from config/.env. Left unset when missing, so MCA-only runs are not blocked.
    baseURL: process.env.BASE_URL || undefined,
    ignoreHTTPSErrors: true, // self-signed UAT certificate
    trace: "off",
    screenshot: "only-on-failure",
    video: "off",
  },
});
