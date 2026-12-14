// Form 93 (49A Individual), e-KYC: "Aadhaar-based Online PAN Application".
// Runs up to the Aadhaar OTP page. The steps after the OTP follow once the VT environment (OTP bypassed) is available.
// The flow and its form rules are in utils/form93/paperlessFlow.js.
const { test } = require("@playwright/test");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const { setupForm93 } = require("../../../utils/Fullform/form93/paperlessFlow");

const INPUT_EXCEL_FILE = "./testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_eKYC-(49A).xlsx";

// ACK_TC_MIN / ACK_TC_MAX, FILTER_FIELDS and ACK_OUTPUT_FILE work as in the other AckGen specs.
const form93 = setupForm93({ mode: "EKYC", inputFile: INPUT_EXCEL_FILE, outputName: "FullFormACKGEN_Individual_eKYC_49A" });
const { selected, runTestCase, coverRemainingRows } = createTestCases(form93);

test.describe.configure({ mode: "parallel" });

test.describe("New Individual 49A (Form 93) e-KYC", { tag: "@Ackgen" }, () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_eKYC-(49A).xlsx (12 rows, 2 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("e-KYC", () => {
    if (selected("Form93_eKYC_TC_01")) test("Form93_eKYC_TC_01 - Resident/No income/physical PAN + e-PAN/both parents, father's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_01");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_02")) test("Form93_eKYC_TC_02 - Resident/House property/only e-PAN/both parents, mother's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_02");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_03")) test("Form93_eKYC_TC_03 - Resident/Salary with office address/PIN code as per Aadhaar not asked", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_03");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_04")) test("Form93_eKYC_TC_04 - Resident/Business or Profession with office address", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_04");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_05")) test("Form93_eKYC_TC_05 - Single parent - Mother/Capital Gains", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_05");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_06")) test("Form93_eKYC_TC_06 - Single parent - Father/Other sources/only e-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_06");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_07")) test("Form93_eKYC_TC_07 - Non-resident/Other sources/passport and TIN given", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_07");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Form93_eKYC_TC_08")) test("Form93_eKYC_TC_08 - Resident but not ordinarily resident/No income", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_08");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });
  });

  test.describe("e-KYC validation", () => {
    if (selected("Form93_eKYC_TC_09")) test("Form93_eKYC_TC_09 - Aadhaar photo consent = No", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_09");
      expect(result).toHaveExpectedResult("You have selected \"No\" option to print photograph on the PAN card as available in Aadhaar. Hence, you are requested to select other than e-KYC & e-Sign (Paperless) mode to submit your application.");
    });

    if (selected("Form93_eKYC_TC_10")) test("Form93_eKYC_TC_10 - Aadhaar photo consent not selected", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_10");
      expect(result).toHaveExpectedResult("Please select consent message!!!");
    });

    if (selected("Form93_eKYC_TC_11")) test("Form93_eKYC_TC_11 - Aadhaar last 4 digits blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_11");
      expect(result).toHaveExpectedResult("Aadhaar is mandatory, as document type selected is Aadhaar for proof of identity/proof of address/proof of date of birth");
    });

    if (selected("Form93_eKYC_TC_12")) test("Form93_eKYC_TC_12 - Declaration capacity = Representative Assessee", async ({ page }) => {
      const result = await runTestCase(page, "Form93_eKYC_TC_12");
      expect(result).toHaveExpectedResult("Kindly select capacity of verifier other than RA as mode of application selected is eKYC");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

test.afterEach(form93.writeResults);
