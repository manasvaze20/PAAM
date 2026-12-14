// Form 93 (49A Individual), e-Sign: "PAN Application with supporting documents (Scan, Upload and eSign)".
// Runs up to the Aadhaar OTP page. The steps after the OTP follow once the VT environment (OTP bypassed) is available.
// The flow and its form rules are in utils/form93/paperlessFlow.js.
const { test } = require("@playwright/test");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const { setupForm93 } = require("../../../utils/Fullform/form93/paperlessFlow");

const INPUT_EXCEL_FILE = "./testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_eSign-(49A).xlsx";

// ACK_TC_MIN / ACK_TC_MAX, FILTER_FIELDS and ACK_OUTPUT_FILE work as in the other AckGen specs.
const form93 = setupForm93({ mode: "ESIGN", inputFile: INPUT_EXCEL_FILE, outputName: "FullFormACKGEN_Individual_eSign_49A" });
const { selected, runTestCase, coverRemainingRows } = createTestCases(form93);

test.describe.configure({ mode: "parallel" });

test.describe("New Individual 49A (Form 93) e-Sign", { tag: "@Ackgen" }, () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_eSign-(49A).xlsx (12 rows, 2 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("e-Sign", () => {
    if (selected("Form93_eSign_TC_01")) test("Form93_eSign_TC_01 - Communication address Residence/No income/physical PAN + e-PAN/Aadhaar as proofs", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_01");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_02")) test("Form93_eSign_TC_02 - Communication address Office/House property/only e-PAN/mother's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_02");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_03")) test("Form93_eSign_TC_03 - Salary with office address", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_03");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_04")) test("Form93_eSign_TC_04 - Business or Profession with office address/proofs other than Aadhaar", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_04");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_05")) test("Form93_eSign_TC_05 - Single parent - Mother/Capital Gains", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_05");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_06")) test("Form93_eSign_TC_06 - Single parent - Father/Other sources/only e-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_06");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_07")) test("Form93_eSign_TC_07 - Non-resident/foreign residence address/Other sources", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_07");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eSign_TC_08")) test("Form93_eSign_TC_08 - Resident but not ordinarily resident/No income", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_08");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });
  });

  test.describe("e-Sign validation", () => {
    if (selected("Form93_eSign_TC_09")) test("Form93_eSign_TC_09 - Upload pressed without a photo", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_09");
      expect(result).toHaveExpectedResult("Please select a file and then click on upload");
    });

    if (selected("Form93_eSign_TC_10")) test("Form93_eSign_TC_10 - Supporting document is not a PDF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_10");
      expect(result).toHaveExpectedResult("Kindly upload PDF file with .pdf extension");
    });

    if (selected("Form93_eSign_TC_11")) test("Form93_eSign_TC_11 - Aadhaar last 4 digits blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_11");
      expect(result).toHaveExpectedResult("Kindly fill aadhaar number.");
    });

    if (selected("Form93_eSign_TC_12")) test("Form93_eSign_TC_12 - Name as per Aadhaar blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eSign_TC_12");
      expect(result).toHaveExpectedResult("Kindly fill name as per aadhaar.");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

test.afterEach(form93.writeResults);
