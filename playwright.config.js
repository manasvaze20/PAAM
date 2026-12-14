// @ts-check
const { defineConfig } = require("@playwright/test");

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
    baseURL: "https://172.19.75.207/paam/endUserRegisterContact.html",
    ignoreHTTPSErrors: true, // self-signed UAT certificate
    trace: "off",
    screenshot: "only-on-failure",
    video: "off",
  },
});
