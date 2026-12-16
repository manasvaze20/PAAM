// Assisted module, Individual, e-Sign: dummy client page, Aadhaar and consent, full form, review, up to the OTP page.
// ASSISTED_OTP_BYPASS=1 (VT, where the OTP is bypassed) continues to the acknowledgement number.
// The flow is in utils/Assisted/assistedFlow.js, the page code in pages/Assisted/AssistedPANForm.js.
const { test } = require("@playwright/test");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const { setupAssisted } = require("../../../utils/Assisted/assistedFlow");

const INPUT_EXCEL_FILE = "./testdata/Assisted/SanityFlows/AssistedACKGEN_Individual_eSign.xlsx";

// ACK_TC_MIN / ACK_TC_MAX, FILTER_FIELDS and ACK_OUTPUT_FILE work as in the Fullform AckGen specs.
const assisted = setupAssisted({ mode: "ESIGN", inputFile: INPUT_EXCEL_FILE, outputName: "AssistedACKGEN_Individual_eSign" });
const { selected, runTestCase, coverRemainingRows } = createTestCases(assisted);

test.describe.configure({ mode: "parallel" });

test.describe("Assisted Individual e-Sign", { tag: ["@Ackgen", "@Assisted"] }, () => {
  // <generated-test-cases>
  // Source: testdata/Assisted/SanityFlows/AssistedACKGEN_Individual_eSign.xlsx (15 rows, 2 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("e-Sign", () => {
    if (selected("Assisted_eSign_TC_01")) test("Assisted_eSign_TC_01 - Communication address Residence/No income/physical PAN + e-PAN/Aadhaar as proofs", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_01");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_02")) test("Assisted_eSign_TC_02 - Communication address Office/House property/only e-PAN/mother's name on card", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_02");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_03")) test("Assisted_eSign_TC_03 - Salary with office address", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_03");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_04")) test("Assisted_eSign_TC_04 - Business or Profession with office address", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_04");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_05")) test("Assisted_eSign_TC_05 - Single parent - Mother/Capital Gains", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_05");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_06")) test("Assisted_eSign_TC_06 - Single parent - Father/Other sources/only e-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_06");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_07")) test("Assisted_eSign_TC_07 - Non-resident/foreign residence address/Other sources/Representative Assessee with PAN", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_07");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });

    if (selected("Assisted_eSign_TC_08")) test("Assisted_eSign_TC_08 - Resident but not ordinarily resident/No income/Representative Assessee with Aadhaar", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_08");
      expect(result).toHaveExpectedResult("OTP page should be displayed");
    });
  });

  test.describe("e-Sign validation", () => {
    if (selected("Assisted_eSign_TC_09")) test("Assisted_eSign_TC_09 - Aadhaar page - name as per Aadhaar blank", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_09");
      expect(result).toHaveExpectedResult("Name As Per Aadhaar is mandatory.");
    });

    if (selected("Assisted_eSign_TC_10")) test("Assisted_eSign_TC_10 - Aadhaar page - Aadhaar number with a wrong last digit", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_10");
      expect(result).toHaveExpectedResult("Provided Aadhaar is invalid Kindly enter correct Aadhaar");
    });

    if (selected("Assisted_eSign_TC_11")) test("Assisted_eSign_TC_11 - Aadhaar page - applicant is a minor", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_11");
      expect(result).toHaveExpectedResult("Minor applicant is not applicable.");
    });

    if (selected("Assisted_eSign_TC_12")) test("Assisted_eSign_TC_12 - Form - photo not uploaded", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_12");
      expect(result).toHaveExpectedResult("Please select Photo to upload");
    });

    if (selected("Assisted_eSign_TC_13")) test("Assisted_eSign_TC_13 - Form - signature not uploaded", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_13");
      expect(result).toHaveExpectedResult("Please Select Signature to upload");
    });

    if (selected("Assisted_eSign_TC_14")) test("Assisted_eSign_TC_14 - Form - supporting document is not a PDF", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_14");
      expect(result).toHaveExpectedResult("Accepted Format for Document is pdf.");
    });

    if (selected("Assisted_eSign_TC_15")) test("Assisted_eSign_TC_15 - Form - Non-resident without passport number", async ({ page }) => {
      const result = await runTestCase(page, "Assisted_eSign_TC_15");
      expect(result).toHaveExpectedResult("Passport Number is mandatory for selected Residential detail.");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

test.afterEach(assisted.writeResults);
