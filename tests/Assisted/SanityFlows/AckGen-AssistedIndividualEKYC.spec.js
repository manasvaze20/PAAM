// Assisted module, Individual, e-KYC: dummy client page, Aadhaar and consent, full form, review, up to the OTP page.
// ASSISTED_OTP_BYPASS=1 (VT, where the OTP is bypassed) continues to the acknowledgement number.
// The flow is in utils/Assisted/assistedFlow.js, the page code in pages/Assisted/AssistedPANForm.js.
const { test } = require("@playwright/test");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const { setupAssisted } = require("../../../utils/Assisted/assistedFlow");

const INPUT_EXCEL_FILE = "./testdata/Assisted/SanityFlows/AssistedACKGEN_Individual_eKYC.xlsx";

// ACK_TC_MIN / ACK_TC_MAX, FILTER_FIELDS and ACK_OUTPUT_FILE work as in the Fullform AckGen specs.
const assisted = setupAssisted({ mode: "EKYC", inputFile: INPUT_EXCEL_FILE, outputName: "AssistedACKGEN_Individual_eKYC" });
const { selected, runTestCase, coverRemainingRows } = createTestCases(assisted);

test.describe.configure({ mode: "parallel" });

test.describe("Assisted Individual e-KYC", { tag: ["@Ackgen", "@Assisted"] }, () => {
  // <generated-test-cases>
  // Source: testdata/Assisted/SanityFlows/AssistedACKGEN_Individual_eKYC.xlsx (17 rows, 2 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("e-KYC", () => {
    if (selected("Assisted_eKYC_TC_01")) test("Assisted_eKYC_TC_01 - Resident/No income/physical PAN + e-PAN/both parents, father's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_01");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_02")) test("Assisted_eKYC_TC_02 - Resident/House property/only e-PAN/both parents, mother's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_02");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_03")) test("Assisted_eKYC_TC_03 - Resident/Salary", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_03");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_04")) test("Assisted_eKYC_TC_04 - Resident/Business or Profession", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_04");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_05")) test("Assisted_eKYC_TC_05 - Single parent - Mother/Capital Gains", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_05");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_06")) test("Assisted_eKYC_TC_06 - Single parent - Father/Other sources/only e-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_06");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_07")) test("Assisted_eKYC_TC_07 - Resident/Other sources/passport and TIN given", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_07");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eKYC_TC_08")) test("Assisted_eKYC_TC_08 - Resident/No income/no landline number", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_08");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });
  });

  test.describe("e-KYC validation", () => {
    if (selected("Assisted_eKYC_TC_09")) test("Assisted_eKYC_TC_09 - Aadhaar page - Aadhaar number blank", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_09");
      expect(result).toHaveExpectedResult("Aadhaar number is mandatory.");
    });

    if (selected("Assisted_eKYC_TC_10")) test("Assisted_eKYC_TC_10 - Aadhaar page - Aadhaar number with a wrong last digit", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_10");
      expect(result).toHaveExpectedResult("Provided Aadhaar is invalid Kindly enter correct Aadhaar");
    });

    if (selected("Assisted_eKYC_TC_11")) test("Assisted_eKYC_TC_11 - Aadhaar page - applicant is a minor", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_11");
      expect(result).toHaveExpectedResult("Minor applicant is not applicable.");
    });

    if (selected("Assisted_eKYC_TC_12")) test("Assisted_eKYC_TC_12 - Aadhaar page - date of birth blank", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_12");
      expect(result).toHaveExpectedResult("Date of birth is mandatory.");
    });

    if (selected("Assisted_eKYC_TC_13")) test("Assisted_eKYC_TC_13 - Aadhaar page - first name with a digit", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_13");
      expect(result).toHaveExpectedResult("Invalid applicant first name");
    });

    if (selected("Assisted_eKYC_TC_14")) test("Assisted_eKYC_TC_14 - Form - passport number shorter than 6 characters", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_14");
      expect(result).toHaveExpectedResult("Passport Number must be alphanumeric and 6 to 12 characters.");
    });

    if (selected("Assisted_eKYC_TC_15")) test("Assisted_eKYC_TC_15 - Form - designation blank", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_15");
      expect(result).toHaveExpectedResult("Designation of Applicant is mandatory.");
    });

    if (selected("Assisted_eKYC_TC_16")) test("Assisted_eKYC_TC_16 - Form - supporting document not uploaded", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_16");
      expect(result).toHaveExpectedResult("Please select a file and then click on upload");
    });

    if (selected("Assisted_eKYC_TC_17")) test("Assisted_eKYC_TC_17 - Aadhaar page - gender not selected", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eKYC_TC_17");
      expect(result).toHaveExpectedResult("Gender is mandatory.");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

test.afterEach(assisted.writeResults);
