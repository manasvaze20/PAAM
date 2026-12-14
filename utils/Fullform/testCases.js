// Explicit, assertion-based test cases for the data-driven PAN specs.
//
// Each spec lists its test cases block by block (one test.describe per Excel "Field", one test per
// Excel row), generated from its mapped workbook by scripts/generate-test-cases.js:
//
//   test.describe("Last name", () => {
//     if (selected("CR_TC_01")) test("CR_TC_01 - Only Alphabets", async ({ page }) => {
//       const result = await runTestCase(page, "CR_TC_01");
//       expect(result).toHaveExpectedResult("Field should accept data");
//     });
//   });
//
// runTestCase() runs the spec's flow with the data of that Excel row and returns what happened.
// toHaveExpectedResult() asserts it against the row's "Expected Error message":
//   - "... should accept data"                          -> no validation error was raised
//   - "Acknowledg(e)ment number should be generated"    -> an acknowledgement number was captured
//   - "Token number should be generated"                -> a token number was captured
//   - "OTP page should be displayed"                   -> the flow reached the Aadhaar OTP page
//   - any other text                                    -> that error message was shown (dialog or inline)
// The verdict is written to the output workbook: TestResult (PASS/FAIL), Expected_Result, Assertion.
const { test, expect: baseExpect } = require("@playwright/test");

const EXPECTED_COLUMN = "Expected Error message";

function expectedOf(row) {
  if (!row) return "";
  if (row[EXPECTED_COLUMN] !== undefined) return String(row[EXPECTED_COLUMN] ?? "").trim();
  const key = Object.keys(row).find((k) => /^expected/i.test(k.trim()));
  return key ? String(row[key] ?? "").trim() : "";
}

// Lower-case words only, so punctuation and spacing differences do not matter.
function normalize(text) {
  return String(text ?? "")
    .replace(/^\s*(dialog|inline)\s*:\s*/i, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function expectationKind(expected) {
  const e = normalize(expected);
  if (!e || e === "na") return "none";
  if (/acknowledg\w*\s+(number\s+|no\s+)?should\s+be\s+generated/.test(e)) return "ack";
  if (/token\s+(number\s+|no\s+)?should\s+be\s+generated/.test(e)) return "token";
  if (/otp\s+(page\s+|screen\s+)?should\s+be\s+(displayed|shown)/.test(e)) return "otp";
  if (/should\s+accept|accepts?\s+(the\s+)?data/.test(e)) return "accept";
  return "error";
}

const isValidationMessage = (m) => /^\s*(dialog|inline)\s*:/i.test(String(m || ""));
const isNotExecutedMessage = (m) => /^\s*(env|skipped)\s*:/i.test(String(m || ""));

// Compare the actual outcome of one test case with its expected result.
function evaluate(expected, result) {
  const kind = expectationKind(expected);
  const { message = "", ack = "", token = "", thrown = null } = result || {};
  const actual = thrown ? `Exception: ${String(thrown.message || thrown).split("\n")[0]}` : message || "(no result recorded)";
  const out = (pass, detail) => ({ kind, pass, actual, detail });

  if (thrown && kind !== "error") return out(false, `The flow stopped before the expected result could be checked: ${actual}`);
  if (isNotExecutedMessage(message)) return out(false, `Expected result not verified, the flow did not reach it: ${message}`);

  switch (kind) {
    case "ack":
      return ack && !/pending/i.test(ack)
        ? out(true, `Acknowledgement number generated: ${ack}`)
        : out(false, `No acknowledgement number generated. Actual: ${actual}`);
    case "token":
      return token
        ? out(true, `Token number generated: ${token}`)
        : out(false, `No token number generated. Actual: ${actual}`);
    case "otp":
      return /^OTP page displayed/i.test(message)
        ? out(true, message)
        : out(false, `OTP page not displayed. Actual: ${actual}`);
    case "accept":
      return !isValidationMessage(message) && /accept|generated/i.test(message)
        ? out(true, "Field accepted the data (no validation error)")
        : out(false, `Expected the field to accept the data, but got: ${actual}`);
    case "error": {
      if (thrown) return out(false, `Expected error "${expected}" but the flow failed: ${actual}`);
      const want = normalize(expected);
      const got = normalize(message);
      const shown = isValidationMessage(message) && got && (got.includes(want) || (got.length >= 8 && want.includes(got)));
      return shown
        ? out(true, `Expected error shown: ${message}`)
        : out(false, `Expected error "${expected}" but got: ${actual}`);
    }
    default:
      return out(false, `No expected result in the "${EXPECTED_COLUMN}" column`);
  }
}

// expect(result).toHaveExpectedResult(expected): asserts one test case and records the verdict
// (TestResult / Expected_Result / Assertion) in that row of the output workbook.
const expect = baseExpect.extend({
  toHaveExpectedResult(result, expected) {
    const verdict = evaluate(expected, result);
    if (result && typeof result.record === "function") result.record(expected, verdict);
    const pass = verdict.pass;
    const message = () =>
      `${this.utils.matcherHint("toHaveExpectedResult", result?.id || "result", "expected", { isNot: this.isNot })}\n\n` +
      `Test case: ${result?.id || "?"}\n` +
      `Expected:  ${this.utils.printExpected(expected)}\n` +
      `Actual:    ${this.utils.printReceived(verdict.actual)}\n` +
      `${verdict.detail}`;
    return { pass, message, name: "toHaveExpectedResult", expected, actual: verdict.actual };
  },
});

/**
 * Set up the test cases of one spec.
 * @param {object}   cfg
 * @param {object[]} cfg.testData    rows selected for this run (after TC range / field filters), each with __rowIndex
 * @param {object}   cfg.dataManager ExcelTestDataManager of the spec
 * @param {Function} cfg.execute     async (page, row, index) => runs the flow for one row and records the actual result
 * @param {Map}      [cfg.runScopedResults] the spec's per-run result map (used by its end-of-run console summary)
 * @returns {{ selected: Function, runTestCase: Function, coverRemainingRows: Function }}
 */
function createTestCases({ testData, dataManager, execute, runScopedResults }) {
  const allRows = dataManager.getAllTestData();
  const chosen = new Map(testData.map((row, index) => [row.__rowIndex, { row, index }]));
  const listed = new Set();
  const idOf = (r) => String(r?.Test_case_no ?? "").trim();
  const excelRowOf = (rowIndex) => rowIndex + 2; // header is Excel row 1

  function find(id, excelRow) {
    if (excelRow) {
      const i = excelRow - 2;
      if (idOf(allRows[i]) === id) return i;
    }
    const matches = allRows.map((r, i) => (idOf(r) === id ? i : -1)).filter((i) => i >= 0);
    return matches.length === 1 ? matches[0] : -1;
  }

  /** Whether this test case runs in this run (it may be filtered out by TC range / FILTER_FIELDS). */
  function selected(id, options = {}) {
    const rowIndex = find(id, options.row);
    if (rowIndex < 0) {
      console.warn(`⚠️ Test case ${id}${options.row ? ` (row ${options.row})` : ""} is in the spec but not in the Excel; regenerate the spec: node scripts/Fullform/generate-test-cases.js`);
      return false;
    }
    listed.add(rowIndex);
    return chosen.has(rowIndex);
  }

  /** Run the flow for one test case and return its actual outcome, for toHaveExpectedResult(). */
  async function runTestCase(page, id, options = {}) {
    const rowIndex = find(id, options.row);
    if (rowIndex < 0 || !chosen.has(rowIndex)) throw new Error(`Test case ${id} is not in the Excel rows selected for this run`);
    const { row, index } = chosen.get(rowIndex);
    const excelExpected = expectedOf(allRows[rowIndex]);
    // Read by reporters/mis-reporter.js: which output workbook row holds this test's result.
    test.info().annotations.push(
      { type: "Expected", description: excelExpected || "(blank)" },
      { type: "OutputWorkbook", description: require("path").resolve(dataManager.outputFilePath) },
      { type: "ExcelRow", description: String(excelRowOf(rowIndex)) }
    );

    let thrown = null;
    try {
      await execute(page, row, index);
    } catch (error) {
      thrown = error;
    }

    const r = allRows[rowIndex] || {};
    return {
      id,
      excelRow: excelRowOf(rowIndex),
      message: String(r.ActualError ?? "").trim(),
      ack: String(r.Acknowledgement_Number ?? "").trim(),
      token: String(r.Token_Number ?? "").trim(),
      thrown,
      record(expected, verdict) {
        if (normalize(expected) !== normalize(excelExpected)) {
          console.warn(`⚠️ ${id}: expected result in the spec ("${expected}") differs from the Excel ("${excelExpected}"); regenerate the spec: node scripts/Fullform/generate-test-cases.js`);
        }
        r.Expected_Result = expected;
        r.TestResult = verdict.pass ? "PASS" : "FAIL";
        r.Assertion = verdict.detail;
        if (!r.ActualError && thrown) r.ActualError = verdict.actual;
        if (!r.ExecutedAt && dataManager.constructor.formatExecutedAtTimestamp) {
          r.ExecutedAt = dataManager.constructor.formatExecutedAtTimestamp();
        }
        if (runScopedResults) runScopedResults.set(rowIndex, { status: r.TestResult, errorMessage: r.ActualError || verdict.actual });
        test.info().annotations.push({ type: "Actual", description: verdict.actual }, { type: "Assertion", description: verdict.detail });
        // Read by reporters/mis-reporter.js (SanityFlow output Excel; the PDF is copied before the next run wipes test-results/)
        const pdf = String(r.Downloaded_PDF_Path ?? "").trim();
        if (r.Acknowledgement_Number) test.info().annotations.push({ type: "Acknowledgement", description: String(r.Acknowledgement_Number) });
        if (r.Token_Number) test.info().annotations.push({ type: "Token", description: String(r.Token_Number) });
        if (pdf) test.info().annotations.push({ type: "PDF", description: require("path").resolve(pdf) });
        console.log(`${verdict.pass ? "✅" : "❌"} ${id} | expected: ${expected} | actual: ${verdict.actual} | ${r.TestResult}`);
      },
    };
  }

  /** Excel rows not listed in the spec yet still run, in their own block, so new rows are never dropped. */
  function coverRemainingRows() {
    const missing = [...chosen.keys()].filter((i) => !listed.has(i));
    if (!missing.length) return;
    console.warn(`⚠️ ${missing.length} Excel row(s) are not listed in this spec yet; they run under "Not yet listed in the spec". Regenerate: node scripts/Fullform/generate-test-cases.js`);
    test.describe("Not yet listed in the spec", () => {
      for (const i of missing) {
        const r = allRows[i];
        const id = idOf(r);
        test(`${id || "Row"} (row ${excelRowOf(i)}) - ${String(r.Scenario ?? "").replace(/\s+/g, " ").trim() || "Test case"}`, async ({ page }) => {
          const result = await runTestCase(page, id, { row: excelRowOf(i) });
          expect(result).toHaveExpectedResult(expectedOf(r));
        });
      }
    });
  }

  return { selected, runTestCase, coverRemainingRows };
}

module.exports = { expect, createTestCases, evaluate, expectationKind, expectedOf, normalize, EXPECTED_COLUMN };
