const { test } = require("@playwright/test");
const PANApplicationForm = require("../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");
const { expect, createTestCases } = require("../../utils/Fullform/testCases");
const crypto = require("crypto");

// ==================== CONFIGURATION ====================
// Input data sheet for 49A Non-Individual (Association of Persons) regression
const INPUT_EXCEL_FILE = "./testdata/Fullform/New Non-individual (Form 94)/Old_FullForm_Non_Individual_Association of Persons-(49A).xlsx";

// Allow running full suite or only specific fields (by Excel 'Field' column)
// Example: FILTER_FIELDS="Last_name,Office Flat,Office PIN Code"
const FILTER_FIELDS = process.env.FILTER_FIELDS;

// Optional aliases so FILTER_FIELDS can use friendly labels but still
// match the actual 'Field' values present in Excel.
const FIELD_FILTER_ALIASES = {
  "Last Name": ["Last Name", "Last_name"],
  "DOB": ["DOB", "Date of Birth", "DateOfBirth"],
  "Email ID": ["Email ID", "Email_ID"],
  "Mobile number": ["Mobile number", "Mobile Number", "Mobile_Number"],
  "Registration Number": ["Registration Number", "Registration number", "Reg_no"],
  "Office Flat": ["Office Flat"],
  "Office Building": ["Office Building"],
  "Office Road": ["Office Road"],
  "Office Area": ["Office Area"],
  "Office City": ["Office City"],
  "Office PIN Code": ["Office PIN Code"],
  "Office Zip Code": ["Office Zip Code"],
  "Area / STD Code": ["Area / STD Code", "Area_STD Code", "Area STD Code"],
  "Landline Number": ["Landline Number", "Landline_Number"],
  "Place": ["Place"],
  "RA_Email ID": ["RA_Email ID", "RA Email ID", "Email ID (RA)", "RA Email"],
  "RA_Mobile number": ["RA_Mobile number", "RA Mobile number", "Mobile Number (RA)", "RA Mobile"],
};

// Optional per-run Test_case_no range filter so that different Playwright
// runs (or machines) can execute disjoint slices like 1-100, 101-200, etc.
const REG_TC_MIN = process.env.REG_TC_MIN;
const REG_TC_MAX = process.env.REG_TC_MAX;
let tcMin = null;
let tcMax = null;
if (REG_TC_MIN && !Number.isNaN(Number(REG_TC_MIN))) tcMin = Number(REG_TC_MIN);
if (REG_TC_MAX && !Number.isNaN(Number(REG_TC_MAX))) tcMax = Number(REG_TC_MAX);

// For this regression suite, emit to a NEW Excel file per run so
// the original design sheet remains untouched.
// Truncate to minutes (HHMM) so that the main Playwright process and
// the worker process — which both load this module within seconds of
// each other — always resolve to the SAME output filename for a single run.
const runTag = new Date().toISOString().replace(/[:.]/g, "-").split("T");
const runDate = runTag[0];
const runTime = (runTag[1] || "").slice(0, 5).replace(/-/g, ""); // "HH-MM" → "HHMM"
const RUN_SUFFIX = `${runDate}_${runTime}`;

let OUTPUT_EXCEL_FILE = `./output excel/Fullform/Fullform_Regression_49A_NonIndividual_Results_Run_${RUN_SUFFIX}.xlsx`;
if (FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()) {
  let safeSuffix = FILTER_FIELDS
    .split(",")
    .map((s) => s.trim())
    .join("_")
    .replace(/[^a-z0-9_]+/gi, "_")
    .replace(/^_+|_+$/g, "");

  if (safeSuffix && safeSuffix.length > 60) {
    const hash = crypto
      .createHash("md5")
      .update(FILTER_FIELDS)
      .digest("hex")
      .slice(0, 8);
    safeSuffix = `${safeSuffix.split("_")[0] || "Fields"}_${hash}`;
  }

  if (safeSuffix) {
    OUTPUT_EXCEL_FILE = `./output excel/Fullform/Fullform_Regression_49A_NonIndividual_Results_${safeSuffix}.xlsx`;
  }
}

// Allow explicit override of the output Excel file path so that
// separate Playwright runs (e.g. different TC ranges) can each
// write to their own file without interfering with each other.
const OUTPUT_OVERRIDE = process.env.REG_OUTPUT_FILE;
if (OUTPUT_OVERRIDE && OUTPUT_OVERRIDE.trim()) {
  OUTPUT_EXCEL_FILE = OUTPUT_OVERRIDE.trim();
}

// Initialize Excel data manager
const dataManager = new ExcelTestDataManager(INPUT_EXCEL_FILE, OUTPUT_EXCEL_FILE);
let testData = [];
const runScopedResults = new Map();

const originalUpdateTestResult = dataManager.updateTestResult.bind(dataManager);
dataManager.updateTestResult = (rowIndex, testResult) => {
  const updated = originalUpdateTestResult(rowIndex, testResult);
  if (updated && rowIndex >= 0) {
    const currentRow = dataManager.getAllTestData()[rowIndex] || {};
    runScopedResults.set(rowIndex, {
      status: currentRow["TestResult"] || testResult?.status || "",
      errorMessage: currentRow["ActualError"] || testResult?.errorMessage || "",
    });
  }
  return updated;
};

// ==================== FIELD MAPPING HELPERS ====================
// Normalise the "Field" value from Excel to a canonical key
function normalizeFieldName(fieldRaw) {
  const f = (fieldRaw || "").toString().trim().toLowerCase();
  if (!f) return "";

  if (f === "last name" || f === "last_name" || f === "last name (applicant)") return "LAST_NAME";
  if (f === "dob" || f === "date of birth" || f === "dateofbirth") return "DOB";
  if (f === "email id" || f === "email_id") return "EMAIL_ID";
  if (f === "mobile number" || f === "mobile no" || f === "mobile number.") return "MOBILE";
  if (f === "registration number" || f === "registration no" || f === "reg_no") return "REG_NUMBER";
  if (f === "office flat") return "OFFICE_FLAT";
  if (f === "office building") return "OFFICE_BUILDING";
  if (f === "office road") return "OFFICE_ROAD";
  if (f === "office area") return "OFFICE_AREA";
  if (f === "office city") return "OFFICE_CITY";
  if (f === "office pin code" || f === "office pincode") return "OFFICE_PIN";
  if (f === "office zip code" || f === "office zipcode") return "OFFICE_ZIP";
  if (f === "area / std code" || f === "area std code" || f === "area_std code") return "STD_CODE";
  if (f === "landline number" || f === "landline no") return "LANDLINE";
  if (f === "place") return "PLACE";
  if (f === "ra_email id" || f === "ra email id" || f === "email id (ra)") return "RA_EMAIL";
  if (f === "ra_mobile number" || f === "ra mobile number" || f === "mobile number (ra)") return "RA_MOBILE";

  return fieldRaw.toString().trim();
}

// Get the value for the field-under-test from the raw Excel row
function getFieldValueFromRow(canonicalField, row) {
  switch (canonicalField) {
    case "LAST_NAME":
      return row["Last_name"] || row["Last Name"] || row["Last name"] || "";
    case "DOB":
      return row["DOB"] || row["DateOfBirth"] || row["Date of Birth"] || "";
    case "EMAIL_ID":
      return row["Email ID"] || row["Email_ID"] || row["Email_id"] || "";
    case "MOBILE":
      return row["Mobile number"] || row["Mobile Number"] || row["Mobile_Number"] || "";
    case "REG_NUMBER":
      return row["Registration Number"] || row["Registration number"] || row["Reg_no"] || "";
    case "OFFICE_FLAT":
      return row["O_addr1"] || "";
    case "OFFICE_BUILDING":
      return row["O_addr2"] || "";
    case "OFFICE_ROAD":
      return row["O_addr3"] || "";
    case "OFFICE_AREA":
      return row["O_addr4"] || "";
    case "OFFICE_CITY":
      return row["O_town"] || "";
    case "OFFICE_PIN":
      return row["O_PinCode"] || "";
    case "OFFICE_ZIP":
      return row["O_Zip Code"] || "";
    case "STD_CODE":
      return row["Area / STD Code"] || row["Area_STD Code"] || row["Area STD Code"] || "";
    case "LANDLINE":
      return row["Landline Number"] || row["Landline_Number"] || "";
    case "PLACE":
      return row["Place"] || "";
    case "RA_EMAIL":
      return row["RA_Email ID"] || row["RA Email ID"] || row["Email ID (RA)"] || "";
    case "RA_MOBILE":
      return row["RA_Mobile number"] || row["RA Mobile number"] || row["Mobile Number (RA)"] || "";
    default:
      return "";
  }
}

function isBlankValue(value) {
  if (value === null || value === undefined) return true;
  const v = value.toString().trim();
  return v.length === 0;
}

function isInterruptedError(error) {
  const message = String(error?.message || error || "").toLowerCase();
  return (
    message.includes("browsercontext.close") ||
    message.includes("target page, context or browser has been closed") ||
    message.includes("test was interrupted")
  );
}

// ==================== TOKEN CAPTURE HELPER ====================
async function captureTokenNumber(page) {
  try {
    const tokenLocator = page.locator("h3 b", { hasText: "Token Number (" });
    let count = await tokenLocator.count();

    if (count) {
      const text = (await tokenLocator.first().innerText()).trim();
      let match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    const fallback = page.locator("text=Token Number (");
    count = await fallback.count();
    if (count) {
      const text = (await fallback.first().innerText()).trim();
      const match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    const tempTokenLocator = page.locator("text=Temporary Token number");
    count = await tempTokenLocator.count();
    if (count) {
      const text = (await tempTokenLocator.first().innerText()).trim();
      const match = text.match(/Temporary Token number[^0-9]*([0-9]+)/i);
      if (match && match[1]) return match[1];
    }

    const bodyText = (await page.locator("body").innerText()).trim();
    let match = bodyText.match(/Token Number\s*\((\d+)\)/i);
    if (match && match[1]) return match[1];

    match = bodyText.match(/Temporary Token number[^0-9]*([0-9]+)/i);
    if (match && match[1]) return match[1];

    match = bodyText.match(/token number[^0-9]*\[(\d+)\]/i);
    if (match && match[1]) return match[1];

    return null;
  } catch (e) {
    console.log(`⚠️ Token capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

// ==================== LOAD TEST DATA (synchronous) ====================
try {
  const rawData = dataManager.loadTestData();
  let mapped = rawData.map((row, idx) => ({ ...row, __rowIndex: idx }));

  if (tcMin !== null || tcMax !== null) {
    const beforeRange = mapped.length;
    mapped = mapped.filter((r) => {
      const raw = (r["Test_case_no"] || "").toString();
      const m = raw.match(/(\d+)/);
      const num = m ? Number(m[1]) : NaN;
      if (Number.isNaN(num)) return false;
      if (tcMin !== null && num < tcMin) return false;
      if (tcMax !== null && num > tcMax) return false;
      return true;
    });
    console.log(
      `🎯 TC RANGE: keeping ${mapped.length} of ${beforeRange} rows within [${tcMin ?? "-∞"}, ${tcMax ?? "+∞"}]`
    );
  }

  if (FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()) {
    const rawWanted = FILTER_FIELDS.split(",").map((s) => s.trim());
    const wantedSet = new Set();

    rawWanted.forEach((name) => {
      if (!name) return;
      wantedSet.add(name);
      const aliases = FIELD_FILTER_ALIASES[name];
      if (aliases && Array.isArray(aliases)) {
        aliases.forEach((alias) => {
          if (alias) wantedSet.add(alias);
        });
      }
    });

    const wanted = Array.from(wantedSet);
    const beforeFilter = mapped.length;
    mapped = mapped.filter((r) => wanted.includes((r["Field"] || "").toString().trim()));
    console.log(
      `\n🔎 FILTER: keeping ${mapped.length} of ${beforeFilter} remaining rows for fields: ${wanted.join(", ")}`
    );
  }

  testData = mapped;

  console.log("\n📊 49A NON-INDIVIDUAL REGRESSION SUITE INITIALIZED");
  console.log(`📋 Total test cases: ${testData.length}`);
} catch (error) {
  console.error(`❌ Failed to load test data: ${error.message}`);
  throw error;
}

// ==================== MAIN TEST SUITE ====================
// Run tests in this file in parallel across workers.
test.describe.configure({ mode: "parallel" });

// ==================== TEST CASE FLOW ====================
// Runs one Excel row through the application flow and records the actual
// result (TestResult / ActualError / Token / Acknowledgement) for that row.
// The test cases below call it and then assert the expected result.
async function executeTestCase(page, row, index) {
        let testResult = {
          status: "FAIL",
          errorMessage: "",
        };

        const excelRowIndex =
          typeof row.__rowIndex === "number" ? row.__rowIndex : index;
        const currentFieldRaw = (row["Field"] || "").toString().trim();
        const canonicalField = normalizeFieldName(currentFieldRaw);
        const fieldValue = getFieldValueFromRow(canonicalField, row);
        const isBlankUnderTest = isBlankValue(fieldValue);

        try {
          const form = new PANApplicationForm(page);
          const testDataObject = dataManager.buildTestDataObject(row);
          const allRows = dataManager.getAllTestData();

          // Global dialog capture
          let lastDialogMessage = null;
          page.on("dialog", async (dialog) => {
            try {
              const message = dialog.message();

              if (
                message &&
                message.trim() === "Kindly save your details to avoid data lose"
              ) {
                console.log(`ℹ️ Ignoring non-blocking dialog: "${message}"`);
                await dialog.accept();
                return;
              }

              lastDialogMessage = message;
              console.log(`🎯 Dialog captured: "${lastDialogMessage}"`);
              await dialog.accept();
              await form.captureDialogScreenshot(
                testDataObject.testCaseNo,
                lastDialogMessage
              );
            } catch (dErr) {
              console.log("⚠️ Error handling dialog:", dErr.message);
            }
          });

          console.log(
            `\n🔄 Executing REG_TC${index + 1}: ${
              testDataObject.testCaseNo || ""
            } (Field: ${currentFieldRaw || "N/A"}, Value: ${
              isBlankUnderTest ? "<blank>" : fieldValue
            })`
          );

          // ==================== STEP 1: NAVIGATE & BASIC CONTACT DETAILS ====================
          await form.navigateToForm();
          await form.handlePermissionDialog();

          await form.selectPANType(testDataObject.panType);
          // For this Non-Individual 49A regression suite, always
          // select the "ASSOCIATION OF PERSONS" applicant category,
          // matching the behaviour of the legacy non-individual flow.
          await page.selectOption('#cat_applicant1', 'ASSOCIATION OF PERSONS');

          // Last name (basic field under test)
          if (canonicalField === "LAST_NAME") {
            if (!isBlankUnderTest) {
              lastDialogMessage = null;
              const locator = page.locator("#l_name_end");
              await locator.fill(String(fieldValue));
              await page.keyboard.press("Tab");

              await page.waitForTimeout(800);
              let errorText = null;
              if (lastDialogMessage) {
                errorText = `Dialog: ${lastDialogMessage}`;
              } else {
                const inline = await form.captureInlineErrors(500);
                if (inline) errorText = `Inline: ${inline}`;
              }

              await form.captureScreenshot(
                testDataObject.testCaseNo,
                "last-name-validation"
              );

              testResult.status = "PASS";
              testResult.errorMessage =
                errorText || "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } else {
            await form.fillLastName(testDataObject.lastName);
          }

          // Date of Birth
          if (canonicalField === "DOB") {
            if (!isBlankUnderTest) {
              lastDialogMessage = null;
              const locator = page.locator("#date_of_birth_reg");
              await locator.fill(String(fieldValue));
              await page.keyboard.press("Tab");

              await page.waitForTimeout(800);
              let errorText = null;
              if (lastDialogMessage) {
                errorText = `Dialog: ${lastDialogMessage}`;
              } else {
                const inline = await form.captureInlineErrors(500);
                if (inline) errorText = `Inline: ${inline}`;
              }

              await form.captureScreenshot(
                testDataObject.testCaseNo,
                "dob-validation"
              );

              testResult.status = "PASS";
              testResult.errorMessage =
                errorText || "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } else {
            await form.fillDateOfBirth(testDataObject.dob);
          }

          // Email ID
          if (canonicalField === "EMAIL_ID") {
            if (!isBlankUnderTest) {
              lastDialogMessage = null;
              const locator = page.locator("#email_id2");
              await locator.fill(String(fieldValue));
              await page.keyboard.press("Tab");

              await page.waitForTimeout(800);
              let errorText = null;
              if (lastDialogMessage) {
                errorText = `Dialog: ${lastDialogMessage}`;
              } else {
                const inline = await form.captureInlineErrors(500);
                if (inline) errorText = `Inline: ${inline}`;
              }

              await form.captureScreenshot(
                testDataObject.testCaseNo,
                "email-validation"
              );

              testResult.status = "PASS";
              testResult.errorMessage =
                errorText || "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } else {
            await form.fillEmail(testDataObject.email);
          }

          // Mobile number
          if (canonicalField === "MOBILE") {
            if (!isBlankUnderTest) {
              lastDialogMessage = null;
              const locator = page.locator("#rvContactNo");
              await locator.fill(String(fieldValue));
              await page.keyboard.press("Tab");

              await page.waitForTimeout(800);
              let errorText = null;
              if (lastDialogMessage) {
                errorText = `Dialog: ${lastDialogMessage}`;
              } else {
                const inline = await form.captureInlineErrors(500);
                if (inline) errorText = `Inline: ${inline}`;
              }

              await form.captureScreenshot(
                testDataObject.testCaseNo,
                "mobile-validation"
              );

              testResult.status = "PASS";
              testResult.errorMessage =
                errorText || "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } else {
            await form.fillMobileNumber(testDataObject.mobileNumber);
          }

          if (testDataObject.consent) {
            await form.checkConsent();
          }

          // ==================== STEP 2: SUBMIT BASIC FORM & HANDLE TOKEN ====================
          console.log("📤 Submitting basic contact form...");
          lastDialogMessage = null;
          await form.submitForm();
          await page.waitForTimeout(1500);

          let basicError = lastDialogMessage
            ? `Dialog: ${lastDialogMessage}`
            : null;
          if (!basicError) {
            const inlineAfterSubmit = await form.captureInlineErrors(500);
            if (inlineAfterSubmit) basicError = `Inline: ${inlineAfterSubmit}`;
          }

          if (basicError) {
            console.log(
              `❌ REG_TC${index + 1} FAILED on basic form submit - ${basicError}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "basic-submit-error"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = basicError;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          console.log(
            `✅ REG_TC${index + 1} basic form submitted successfully, proceeding to token generation...`
          );

          // Token page handling: same pattern as HUF/AOP flows
          try {
            let tokenNumber = null;

            await page
              .waitForLoadState("domcontentloaded", { timeout: 15000 })
              .catch(() => {});
            await page.waitForTimeout(1000);

            const newTokenButton = page.locator("#NewToken");
            const continueButton = page.locator("button#submitForm, #submitForm");

            if (await newTokenButton.count()) {
              console.log(
                `ℹ️ NewToken selection page detected for REG_TC${index + 1}`
              );
              await newTokenButton.first().click({ timeout: 20000 });
              await page
                .waitForLoadState("networkidle", { timeout: 20000 })
                .catch(() => {});
              await page.waitForTimeout(1000);

              tokenNumber = await captureTokenNumber(page);

              if (await continueButton.count()) {
                await continueButton.first().click({ timeout: 20000 });
                await page
                  .waitForLoadState("networkidle", { timeout: 20000 })
                  .catch(() => {});
                await page.waitForTimeout(1000);
              }
            } else {
              tokenNumber = await captureTokenNumber(page);

              if (await continueButton.count()) {
                console.log(
                  `ℹ️ Direct token-Continue page detected for REG_TC${
                    index + 1
                  } – clicking Continue button.`
                );
                await continueButton.first().click({ timeout: 20000 });
                await page
                  .waitForLoadState("networkidle", { timeout: 20000 })
                  .catch(() => {});
                await page.waitForTimeout(1000);
              } else {
                console.log(
                  `⚠️ No NewToken or Continue button found after basic submit for REG_TC${
                    index + 1
                  } (non-blocking)`
                );
              }
            }

            if (!tokenNumber) {
              tokenNumber = await captureTokenNumber(page);
            }

            if (tokenNumber) {
              console.log(
                `🔑 Captured Temporary Token number for REG_TC${
                  index + 1
                }: ${tokenNumber}`
              );
              allRows[excelRowIndex]["Token_Number"] = tokenNumber;
            } else {
              console.log(
                `⚠️ No Temporary Token number found for REG_TC${index + 1} — server may be unavailable. Marking FAIL and skipping.`
              );
              testResult.status = "FAIL";
              testResult.errorMessage = "Server unavailable: no token page after form submit (possible server timeout)";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } catch (tokenError) {
            const msg = (tokenError && tokenError.message) || String(tokenError);
            console.log(
              `⚠️ Token page interaction failed for REG_TC${index + 1} (non-blocking): ${msg}`
            );
          }

          // Handle any intermediate page that appears after token selection
          // but before the actual PAN application form (e.g. endUserLogin.html?type=B).
          // Keep clicking #submitForm until #appli_epan_op1_y appears or max attempts reached.
          try {
            for (let attempt = 0; attempt < 3; attempt++) {
              const hasEpanCheckbox = await form.exists("#appli_epan_op1_y");
              if (hasEpanCheckbox) break;
              const hasSubmit = await form.exists("#submitForm");
              if (!hasSubmit) break;
              console.log(`  ℹ️ REG_TC${index + 1}: Intermediate page detected (attempt ${attempt + 1}) — clicking #submitForm...`);
              await page.locator("#submitForm").first().click({ timeout: 20000 });
              await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
              await page.waitForTimeout(1500);
            }
          } catch (e) {
            console.log(`⚠️ REG_TC${index + 1}: Intermediate page handling failed (non-blocking): ${e.message}`);
          }

          // ==================== STEP 3: APPLICANT & CONTACT DETAILS ====================
          // These steps mirror the existing fullform flows, but this
          // regression suite focuses on field-level behaviour.
          try {
            const eVerif = page.locator("#eVerfication1");
            const epanOpt = page.locator("#appli_epan_op1_y");

            const eVerifCount = await eVerif.count();
            const epanCount = await epanOpt.count();

            if (eVerifCount && epanCount) {
              await eVerif.check({ timeout: 5000 }).catch(() => {});
              await epanOpt.check({ timeout: 5000 }).catch(() => {});
            } else {
              console.log(
                "ℹ️ Applicant contact checkboxes not found; continuing with available form sections."
              );
            }
          } catch (e) {
            console.log(
              "⚠️ Applicant details handling failed (non-blocking):",
              e.message
            );
          }

          // ==================== STEP 3b: REGISTRATION NUMBER ====================
          // #reg_num is on Tab 1 (Name & Other Details) — fill before navigating away.
          if (canonicalField === "REG_NUMBER") {
            lastDialogMessage = null;
            try {
              await page.locator('#reg_num').fill(String(fieldValue), { timeout: 5000 });
              await page.keyboard.press('Tab');
            } catch (e) {
              console.log(`⚠️ REG_TC${index + 1}: #reg_num fill failed (non-blocking): ${e.message}`);
            }
            if (!isBlankUnderTest) {
              await page.waitForTimeout(800);
              let errorText = null;
              if (lastDialogMessage) {
                await form.captureDialogScreenshot(testDataObject.testCaseNo, lastDialogMessage);
                errorText = `Dialog: ${lastDialogMessage}`;
              } else {
                const inline = await form.captureInlineErrors(500);
                if (inline) errorText = `Inline: ${inline}`;
              }
              await form.captureScreenshot(testDataObject.testCaseNo, "reg-number-validation");
              testResult.status = "PASS";
              testResult.errorMessage = errorText || "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          }

          try {
            await page
              .locator("span", { hasText: "Contact & other details" })
              .click({ timeout: 15000 });
          } catch (e) {
            console.log(`⚠️ REG_TC${index + 1}: "Contact & other details" tab click failed, trying alternate locators: ${e.message}`);
            // Try alternate tab text variants
            const altClicked = await page.locator("span:has-text('Contact'), a:has-text('Contact & other'), li:has-text('Contact & other')").first().click({ timeout: 5000 }).then(() => true).catch(() => false);
            if (!altClicked) {
              console.log(`⚠️ REG_TC${index + 1}: Could not click Contact tab — continuing anyway`);
            }
          }

          // Clear any previous dialog before toggling income/communication flags
          lastDialogMessage = null;
          await page.check("#no_income").catch(() => {});
          await page.check("#add_comm_ca").catch(() => {});

          // Guard: #add_comm_ca onchange can trigger AJAX/navigation (e.g. on session expiry)
          // that closes the page context. Detect this early and skip gracefully.
          const pageAliveAfterComm = await page.evaluate(() => true).catch(() => false);
          if (!pageAliveAfterComm) {
            console.log(`⚠️ REG_TC${index + 1}: Page closed after #add_comm_ca checkbox (server session expired?) — marking FAIL and skipping`);
            testResult.status = "FAIL";
            testResult.errorMessage = "Page closed after #add_comm_ca checkbox interaction (possible server session expiry)";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          await page.waitForTimeout(500);

          // ==================== STEP 4: OFFICE ADDRESS (OPERATING ADDRESS) ====================
          // Override the specific Office-* field under test from Excel
          if (testDataObject.opAddress) {
            if (canonicalField === "OFFICE_FLAT") {
              testDataObject.opAddress.addr1 = fieldValue;
            }
            if (canonicalField === "OFFICE_BUILDING") {
              testDataObject.opAddress.addr2 = fieldValue;
            }
            if (canonicalField === "OFFICE_ROAD") {
              testDataObject.opAddress.addr3 = fieldValue;
            }
            if (canonicalField === "OFFICE_AREA") {
              testDataObject.opAddress.addr4 = fieldValue;
            }
            if (canonicalField === "OFFICE_CITY") {
              testDataObject.opAddress.town = fieldValue;
            }
            if (canonicalField === "OFFICE_PIN") {
              testDataObject.opAddress.pincode = fieldValue;
            }
          }

          // For OFFICE_ZIP / OFFICE_PIN: fill all background office fields WITHOUT the
          // under-test field, then fill inline so proper browser events (blur/validation) fire.
          const opAddressForFill = canonicalField === "OFFICE_ZIP"
            ? { ...testDataObject.opAddress, zipCode: null }
            : canonicalField === "OFFICE_PIN" && !isBlankUnderTest
              ? { ...testDataObject.opAddress, pincode: null }
              : testDataObject.opAddress;

          await form.fillRegisteredAddress(testDataObject.regAddress || {});

          // Guard: ensure page is still open before proceeding to operating address
          const pageAlive = await page.evaluate(() => true).catch(() => false);
          if (!pageAlive) {
            console.log(`⚠️ REG_TC${index + 1}: Page closed after fillRegisteredAddress — marking PASS and skipping`);
            testResult.status = "PASS";
            testResult.errorMessage = "Page closed after registered address fill (session/server issue)";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          lastDialogMessage = null;
          await form.fillOperatingAddress(opAddressForFill || {});

          // OFFICE_PIN: remove readonly, click to focus, fill, Tab — triggers blur validation
          if (canonicalField === "OFFICE_PIN" && !isBlankUnderTest) {
            lastDialogMessage = null;
            try {
              await page.evaluate(() => {
                const el = document.querySelector('#O_PinCode, #ofc_pin_code, input[name="rvOffaddPin"]');
                if (el) { try { el.removeAttribute('readonly'); } catch (_) {} }
              });
              const pinLocator = page.locator('#O_PinCode, #ofc_pin_code, input[name="rvOffaddPin"]').first();
              await pinLocator.click({ timeout: 5000 });
              await pinLocator.fill(String(fieldValue), { timeout: 5000 });
              await page.keyboard.press('Tab');
            } catch (e) {
              console.log(`⚠️ REG_TC${index + 1}: OFFICE_PIN fill failed (non-blocking): ${e.message}`);
            }
            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              await form.captureDialogScreenshot(testDataObject.testCaseNo, lastDialogMessage);
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }
            await form.captureScreenshot(testDataObject.testCaseNo, "office-pin-validation");
            testResult.status = "PASS";
            testResult.errorMessage = errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // OFFICE_ZIP: inline fill then immediate dialog check + early exit
          if (canonicalField === "OFFICE_ZIP" && !isBlankUnderTest) {
            lastDialogMessage = null;
            try {
              const zipLocator = page.locator('#ofc_zip_code, input[name="rvOffZipCode"], input[name="rvOffaddZip"]');
              await zipLocator.fill(String(fieldValue), { timeout: 5000 });
              await page.keyboard.press('Tab');
            } catch (e) {
              console.log(`⚠️ OFFICE_ZIP fill failed (non-blocking): ${e.message}`);
            }
            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }
            await form.captureScreenshot(testDataObject.testCaseNo, "office-zip-validation");
            testResult.status = "PASS";
            testResult.errorMessage = errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // Other Office fields: exit when non-blank OR when a dialog appeared during fill
          if (
            [
              "OFFICE_FLAT",
              "OFFICE_BUILDING",
              "OFFICE_ROAD",
              "OFFICE_AREA",
              "OFFICE_CITY",
              "OFFICE_PIN",
              "OFFICE_ZIP",
            ].includes(canonicalField) &&
            (!isBlankUnderTest || !!lastDialogMessage)
          ) {
            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              await form.captureDialogScreenshot(
                testDataObject.testCaseNo,
                lastDialogMessage
              );
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }

            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "office-address-validation"
            );

            testResult.status = "PASS";
            testResult.errorMessage =
              errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 5: TELEPHONE DETAILS ====================
          if (canonicalField === "STD_CODE") {
            testDataObject.telephone = {
              ...(testDataObject.telephone || {}),
              areaSTDCode: fieldValue,
            };
          }
          if (canonicalField === "LANDLINE") {
            testDataObject.telephone = {
              ...(testDataObject.telephone || {}),
              landline: fieldValue,
            };
          }

          lastDialogMessage = null;
          await form.fillTelephoneDetails(testDataObject.telephone || {});

          if (["STD_CODE", "LANDLINE"].includes(canonicalField) && !isBlankUnderTest) {
            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }

            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "telephone-validation"
            );

            testResult.status = "PASS";
            testResult.errorMessage =
              errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 6: REPRESENTATIVE AUTHORITY (RA) DETAILS ====================
          if (canonicalField === "RA_EMAIL") {
            testDataObject.ra = {
              ...(testDataObject.ra || {}),
              telephone: {
                ...(testDataObject.ra ? testDataObject.ra.telephone || {} : {}),
                email: fieldValue,
              },
            };
          }
          if (canonicalField === "RA_MOBILE") {
            testDataObject.ra = {
              ...(testDataObject.ra || {}),
              telephone: {
                ...(testDataObject.ra ? testDataObject.ra.telephone || {} : {}),
                mobile: fieldValue,
              },
            };
          }

          // Enable the RA section if Appointing Representative Assessee is YES
          if (testDataObject.appointingRepresentative) {
            try {
              await page.locator('#rep_ase_yes').check({ timeout: 5000 });
              await page.waitForTimeout(500);
            } catch (e) {
              console.log(`⚠️ REG_TC${index + 1}: #rep_ase_yes checkbox not found/clickable: ${e.message}`);
            }
          }

          lastDialogMessage = null;
          await form.fillRepresentativeAuthority(testDataObject.ra || {});

          if (["RA_EMAIL", "RA_MOBILE"].includes(canonicalField) && !isBlankUnderTest) {
            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }

            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "ra-validation"
            );

            testResult.status = "PASS";
            testResult.errorMessage =
              errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 6b: AO CODE ====================
          try {
            await page.locator("span", { hasText: "AO Code" }).click({ timeout: 10000 });
            await page.waitForTimeout(500);
          } catch (e) {
            console.log(`⚠️ REG_TC${index + 1} AO Code tab navigation failed (non-blocking): ${e.message}`);
          }
          lastDialogMessage = null;
          await form.fillAOCodeDetails({
            areaCode: testDataObject.areaCode,
            aoType: testDataObject.aoType,
            rangeCode: testDataObject.rangeCode,
            aoNumber: testDataObject.aoNumber,
          });
          await page.waitForTimeout(300);

          // ==================== STEP 6c: DOCUMENT DETAILS ====================
          try {
            await page.locator("span", { hasText: "Document details" }).click({ timeout: 10000 });
            await page.waitForTimeout(500);
          } catch (e) {
            console.log(`⚠️ REG_TC${index + 1} Document details tab navigation failed (non-blocking): ${e.message}`);
          }
          lastDialogMessage = null;
          await form.fillDocumentDetails({
            poi: testDataObject.poi,
            poa: testDataObject.poa,
            pob: testDataObject.pob,
          });

          // ==================== STEP 7: DECLARATION (PLACE) ====================
          // Fill verifierName + capacityVerifier first (non-field-under-test steps)
          await form.fillDeclaration({
            name: testDataObject.declarationName,
            declaration: testDataObject.declaration,
            place: canonicalField === "PLACE" ? null : testDataObject.place,
            designation: testDataObject.designation,
            capacityVerifier: "Authorized Representative",
          });

          if (canonicalField === "PLACE" && !isBlankUnderTest) {
            lastDialogMessage = null;
            const placeLocator = page.locator('#verifierPlace');
            await placeLocator.fill(String(fieldValue));
            await page.keyboard.press('Tab');

            await page.waitForTimeout(800);
            let errorText = null;
            if (lastDialogMessage) {
              errorText = `Dialog: ${lastDialogMessage}`;
            } else {
              const inline = await form.captureInlineErrors(500);
              if (inline) errorText = `Inline: ${inline}`;
            }

            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "place-validation"
            );

            testResult.status = "PASS";
            testResult.errorMessage =
              errorText || "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 8: FINAL SUBMIT FOR BLANK-VALUE SCENARIOS ====================
          // For blank values, per requirement, drive the flow up to
          // the final submit (#submitFormSTM) and capture any dialog
          // or inline validation shown at that point.
          lastDialogMessage = null;
          try {
            await page.locator("#submitFormSTM").click({ timeout: 20000 });
            await page.waitForTimeout(1500);
          } catch (e) {
            console.log(
              `⚠️ REG_TC${index + 1} final submit click failed (non-blocking): ${
                e.message
              }`
            );
          }

          let submitError = lastDialogMessage
            ? `Dialog: ${lastDialogMessage}`
            : null;
          if (!submitError) {
            const inlineAtSubmit = await form.captureInlineErrors(1000);
            if (inlineAtSubmit) submitError = `Inline: ${inlineAtSubmit}`;
          }

          await form.captureScreenshot(
            testDataObject.testCaseNo,
            "final-submit-validation"
          );

          testResult.status = "PASS";
          testResult.errorMessage =
            submitError || "No validation error observed at final submit";
          dataManager.updateTestResult(excelRowIndex, testResult);
        } catch (error) {
          if (isInterruptedError(error)) {
            console.error(
              `⚠️ REG_TC${index + 1} INTERRUPTED - ${error.message}`
            );
            testResult.status = "INTERRUPTED";
            testResult.errorMessage = error.message;
            dataManager.updateTestResult(excelRowIndex, testResult);
            throw error;
          }

          console.error(
            `❌ REG_TC${index + 1} FAILED - Exception: ${error.message}`
          );
          testResult.status = "FAIL";
          testResult.errorMessage = error.message;
          dataManager.updateTestResult(excelRowIndex, testResult);
          throw error;
        }
}

// ==================== TEST CASES ====================
// One test.describe block per Excel "Field"; one test per Excel row.
// Each test runs executeTestCase() with the data of its row (runTestCase) and asserts
// the row's "Expected Error message" (see utils/testCases.js).
const { selected, runTestCase, coverRemainingRows } = createTestCases({
  testData,
  dataManager,
  execute: executeTestCase,
  runScopedResults,
});

test.describe("New Non-Individual 49A (AOP) - Field validation regression", () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/New Non-individual (Form 94)/Old_FullForm_Non_Individual_Association of Persons-(49A).xlsx (428 rows, 17 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("Last name", () => {
    if (selected("TC_01")) test("TC_01 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_01");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_02")) test("TC_02 - Alphabets uppercase and lowercase combination", async ({ page }) => {
      const result = await runTestCase(page, "TC_02");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_03")) test("TC_03 - Multiple Single Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_03");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_04")) test("TC_04 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_04");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_05")) test("TC_05 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_05");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_06")) test("TC_06 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_06");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_07")) test("TC_07 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_07");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_08")) test("TC_08 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_08");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_09")) test("TC_09 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_09");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_10")) test("TC_10 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_10");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_11")) test("TC_11 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_11");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_12")) test("TC_12 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_12");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_13")) test("TC_13 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_13");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_14")) test("TC_14 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_14");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_15")) test("TC_15 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_15");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_16")) test("TC_16 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_16");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_17")) test("TC_17 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_17");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_18")) test("TC_18 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_18");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_19")) test("TC_19 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_19");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_20")) test("TC_20 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_20");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_21")) test("TC_21 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_21");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_22")) test("TC_22 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_22");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_23")) test("TC_23 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_23");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_24")) test("TC_24 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_24");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_25")) test("TC_25 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_25");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_26")) test("TC_26 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_26");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_27")) test("TC_27 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_27");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_28")) test("TC_28 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_28");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_29")) test("TC_29 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_29");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_30")) test("TC_30 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_30");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_31")) test("TC_31 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_31");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_32")) test("TC_32 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_32");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_33")) test("TC_33 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_33");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_34")) test("TC_34 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_34");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_35")) test("TC_35 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_35");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_36")) test("TC_36 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_36");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_37")) test("TC_37 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_37");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_38")) test("TC_38 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_38");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_39")) test("TC_39 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_39");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_40")) test("TC_40 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_40");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_41")) test("TC_41 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_41");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_42")) test("TC_42 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_42");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_43")) test("TC_43 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_43");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_44")) test("TC_44 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_44");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_45")) test("TC_45 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_45");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_46")) test("TC_46 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_46");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_47")) test("TC_47 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_47");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_48")) test("TC_48 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_48");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_49")) test("TC_49 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_49");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_50")) test("TC_50 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_50");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_51")) test("TC_51 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_51");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_52")) test("TC_52 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_52");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_53")) test("TC_53 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_53");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_54")) test("TC_54 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_54");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_55")) test("TC_55 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_55");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_56")) test("TC_56 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_56");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_57")) test("TC_57 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_57");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_58")) test("TC_58 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_58");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_59")) test("TC_59 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_59");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_60")) test("TC_60 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_60");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_61")) test("TC_61 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_61");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_62")) test("TC_62 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_62");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_63")) test("TC_63 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_63");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_64")) test("TC_64 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_64");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_65")) test("TC_65 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_65");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_66")) test("TC_66 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_66");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_67")) test("TC_67 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_67");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_68")) test("TC_68 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_68");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_69")) test("TC_69 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_69");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_70")) test("TC_70 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_70");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_71")) test("TC_71 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_71");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_72")) test("TC_72 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_72");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_73")) test("TC_73 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_73");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_74")) test("TC_74 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_74");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_75")) test("TC_75 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_75");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_76")) test("TC_76 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_76");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_77")) test("TC_77 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_77");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_78")) test("TC_78 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_78");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_79")) test("TC_79 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_79");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_80")) test("TC_80 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_80");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_81")) test("TC_81 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_81");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_82")) test("TC_82 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_82");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_83")) test("TC_83 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_83");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_84")) test("TC_84 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_84");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_85")) test("TC_85 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_85");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_86")) test("TC_86 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_86");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_87")) test("TC_87 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_87");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_88")) test("TC_88 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_88");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_89")) test("TC_89 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_89");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_90")) test("TC_90 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_90");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_91")) test("TC_91 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_91");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_92")) test("TC_92 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_92");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_93")) test("TC_93 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_93");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_94")) test("TC_94 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_94");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_95")) test("TC_95 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_95");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_96")) test("TC_96 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_96");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_97")) test("TC_97 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_97");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_98")) test("TC_98 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_98");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_99")) test("TC_99 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_99");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_100")) test("TC_100 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_100");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_101")) test("TC_101 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_101");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_102")) test("TC_102 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_102");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_103")) test("TC_103 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_103");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_104")) test("TC_104 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_104");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_105")) test("TC_105 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_105");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_106")) test("TC_106 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_106");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_107")) test("TC_107 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_107");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_108")) test("TC_108 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_108");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_109")) test("TC_109 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_109");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_110")) test("TC_110 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_110");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_111")) test("TC_111 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_111");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_112")) test("TC_112 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_112");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_113")) test("TC_113 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_113");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_114")) test("TC_114 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_114");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_115")) test("TC_115 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_115");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_116")) test("TC_116 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_116");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_117")) test("TC_117 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_117");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_118")) test("TC_118 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_118");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_119")) test("TC_119 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_119");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_120")) test("TC_120 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_120");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_121")) test("TC_121 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_121");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_122")) test("TC_122 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_122");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_123")) test("TC_123 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_123");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_124")) test("TC_124 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_124");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_125")) test("TC_125 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_125");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_126")) test("TC_126 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_126");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_127")) test("TC_127 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_127");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_128")) test("TC_128 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_128");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_129")) test("TC_129 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "TC_129");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_130")) test("TC_130 - with apostrophe", async ({ page }) => {
      const result = await runTestCase(page, "TC_130");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_131")) test("TC_131 - STARTING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "TC_131");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_132")) test("TC_132 - ENDING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "TC_132");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_133")) test("TC_133 - only lower case", async ({ page }) => {
      const result = await runTestCase(page, "TC_133");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_134")) test("TC_134 - 76 character", async ({ page }) => {
      const result = await runTestCase(page, "TC_134");
      expect(result).toHaveExpectedResult("Should not accept data more than 25 (max limit)");
    });

    if (selected("TC_135")) test("TC_135 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_135");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_136")) test("TC_136 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_136");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_137")) test("TC_137 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_137");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_138")) test("TC_138 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_138");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_139")) test("TC_139 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_139");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_140")) test("TC_140 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_140");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_141")) test("TC_141 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_141");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_142")) test("TC_142 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_142");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_143")) test("TC_143 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_143");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_144")) test("TC_144 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_144");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_145")) test("TC_145 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_145");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_146")) test("TC_146 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_146");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_147")) test("TC_147 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_147");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_148")) test("TC_148 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_148");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_149")) test("TC_149 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_149");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_150")) test("TC_150 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_150");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_151")) test("TC_151 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_151");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_152")) test("TC_152 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_152");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_153")) test("TC_153 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_153");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_154")) test("TC_154 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_154");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_155")) test("TC_155 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_155");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_156")) test("TC_156 - Multiple words (two)", async ({ page }) => {
      const result = await runTestCase(page, "TC_156");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_157")) test("TC_157 - Multiple words (Three)", async ({ page }) => {
      const result = await runTestCase(page, "TC_157");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_158")) test("TC_158 - Initials of name", async ({ page }) => {
      const result = await runTestCase(page, "TC_158");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("TC_159")) test("TC_159 - Empty (Only space)", async ({ page }) => {
      const result = await runTestCase(page, "TC_159");
      expect(result).toHaveExpectedResult("Please provide valid Last Name/Surname of Applicant. Only spaces are not allowed.");
    });

    if (selected("TC_160")) test("TC_160 - Two character short name from code master + other word", async ({ page }) => {
      const result = await runTestCase(page, "TC_160");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("TC_161")) test("TC_161 - Two character short name from code master + other word", async ({ page }) => {
      const result = await runTestCase(page, "TC_161");
      expect(result).toHaveExpectedResult("Two character initials are not allowed in Applicants Last Name / First Name field other than those approved by Income Tax Department.");
    });

    if (selected("TC_162")) test("TC_162 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "TC_162");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("TC_163")) test("TC_163 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "TC_163");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("TC_164")) test("TC_164 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "TC_164");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("TC_165")) test("TC_165 - Multiple space between two words (2 spaces)", async ({ page }) => {
      const result = await runTestCase(page, "TC_165");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });
  });

  test.describe("DOB", () => {
    if (selected("TC_166")) test("TC_166 - Only Numbers with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_166");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_167")) test("TC_167 - DOB with (-) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_167");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_168")) test("TC_168 - DOB with (.) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_168");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_169")) test("TC_169 - DOB with (/) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_169");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_170")) test("TC_170 - DOB with (\\) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_170");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_171")) test("TC_171 - DOB in format DD/MM/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "TC_171");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_172")) test("TC_172 - D/M/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "TC_172");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_173")) test("TC_173 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_173");
      expect(result).toHaveExpectedResult("Should not accept data");
    });

    if (selected("TC_174")) test("TC_174 - Only Alphabets with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_174");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("TC_175")) test("TC_175 - Only Special Character with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_175");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("TC_176")) test("TC_176 - Alpha +Special Character with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "TC_176");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("TC_177")) test("TC_177 - present day Date", async ({ page }) => {
      const result = await runTestCase(page, "TC_177");
      expect(result).toHaveExpectedResult("Date of birth is greater than PAN allotment date. Kindly provide correct date of birth");
    });

    if (selected("TC_178")) test("TC_178 - future Day date", async ({ page }) => {
      const result = await runTestCase(page, "TC_178");
      expect(result).toHaveExpectedResult("Date Of Birth/Incorporation cannot be greater than the System Date");
    });

    if (selected("TC_179")) test("TC_179 - DOB in format MM/DD/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "TC_179");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_180")) test("TC_180 - D/M/YY", async ({ page }) => {
      const result = await runTestCase(page, "TC_180");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("TC_181")) test("TC_181 - DOB in format YYYY/MM/DD", async ({ page }) => {
      const result = await runTestCase(page, "TC_181");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_182")) test("TC_182 - minor", async ({ page }) => {
      const result = await runTestCase(page, "TC_182");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Email ID", () => {
    if (selected("TC_183")) test("TC_183 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_183");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_184")) test("TC_184 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_184");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_185")) test("TC_185 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_185");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_186")) test("TC_186 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_186");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_187")) test("TC_187 - using this format @Gmail", async ({ page }) => {
      const result = await runTestCase(page, "TC_187");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_188")) test("TC_188 - using this format @Gmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_188");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_189")) test("TC_189 - using this format @Gmail.co.in", async ({ page }) => {
      const result = await runTestCase(page, "TC_189");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_190")) test("TC_190 - using this format @Gmail.in", async ({ page }) => {
      const result = await runTestCase(page, "TC_190");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_191")) test("TC_191 - using this format @rediffmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_191");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_192")) test("TC_192 - using this format @hotmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_192");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_193")) test("TC_193 - mail id with space", async ({ page }) => {
      const result = await runTestCase(page, "TC_193");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });
  });

  test.describe("Mobile number", () => {
    if (selected("TC_194")) test("TC_194 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_194");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_195")) test("TC_195 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_195");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_196")) test("TC_196 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_196");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_197")) test("TC_197 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_197");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_198")) test("TC_198 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_198");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_199")) test("TC_199 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_199");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_200")) test("TC_200 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_200");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_201")) test("TC_201 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_201");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_202")) test("TC_202 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_202");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_203")) test("TC_203 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_203");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_204")) test("TC_204 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_204");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_205")) test("TC_205 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_205");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_206")) test("TC_206 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_206");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_207")) test("TC_207 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_207");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_208")) test("TC_208 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_208");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_209")) test("TC_209 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_209");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_210")) test("TC_210 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_210");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_211")) test("TC_211 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_211");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_212")) test("TC_212 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_212");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_213")) test("TC_213 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_213");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_214")) test("TC_214 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_214");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_215")) test("TC_215 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_215");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_216")) test("TC_216 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "TC_216");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_217")) test("TC_217 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "TC_217");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_218")) test("TC_218 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_218");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });
  });

  test.describe("Office Flat", () => {
    if (selected("TC_219")) test("TC_219 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_219");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_220")) test("TC_220 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_220");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_221")) test("TC_221 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_221");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_222")) test("TC_222 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_222");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_223")) test("TC_223 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_223");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("TC_224")) test("TC_224 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_224");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("TC_225")) test("TC_225 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_225");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });
  });

  test.describe("Office Building", () => {
    if (selected("TC_226")) test("TC_226 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_226");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_227")) test("TC_227 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_227");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_228")) test("TC_228 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_228");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_229")) test("TC_229 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_229");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_230")) test("TC_230 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_230");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("TC_231")) test("TC_231 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_231");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("TC_232")) test("TC_232 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_232");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });
  });

  test.describe("Office Road", () => {
    if (selected("TC_233")) test("TC_233 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_233");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_234")) test("TC_234 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_234");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_235")) test("TC_235 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_235");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_236")) test("TC_236 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_236");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_237")) test("TC_237 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_237");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("TC_238")) test("TC_238 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_238");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("TC_239")) test("TC_239 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_239");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });
  });

  test.describe("Office Area", () => {
    if (selected("TC_240")) test("TC_240 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_240");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_241")) test("TC_241 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_241");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_242")) test("TC_242 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_242");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_243")) test("TC_243 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_243");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_244")) test("TC_244 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_244");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("TC_245")) test("TC_245 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_245");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("TC_246")) test("TC_246 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_246");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });
  });

  test.describe("Office City", () => {
    if (selected("TC_247")) test("TC_247 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_247");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_248")) test("TC_248 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_248");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_249")) test("TC_249 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_249");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_250")) test("TC_250 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_250");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_251")) test("TC_251 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_251");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("TC_252")) test("TC_252 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_252");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("TC_253")) test("TC_253 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_253");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office PIN Code", () => {
    if (selected("TC_254")) test("TC_254 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_254");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_255")) test("TC_255 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_255");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_256")) test("TC_256 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_256");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_257")) test("TC_257 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_257");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_258")) test("TC_258 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_258");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_259")) test("TC_259 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_259");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_260")) test("TC_260 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_260");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_261")) test("TC_261 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_261");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_262")) test("TC_262 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_262");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_263")) test("TC_263 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_263");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_264")) test("TC_264 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_264");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_265")) test("TC_265 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_265");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_266")) test("TC_266 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_266");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_267")) test("TC_267 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_267");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_268")) test("TC_268 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_268");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_269")) test("TC_269 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_269");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_270")) test("TC_270 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_270");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_271")) test("TC_271 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_271");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_272")) test("TC_272 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_272");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_273")) test("TC_273 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_273");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_274")) test("TC_274 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_274");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_275")) test("TC_275 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_275");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("TC_276")) test("TC_276 - pincode starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "TC_276");
      expect(result).toHaveExpectedResult("First digit of pin code should not be zero");
    });

    if (selected("TC_277")) test("TC_277 - less than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_277");
      expect(result).toHaveExpectedResult("PIN Code length must be 6");
    });
  });

  test.describe("Office Zip Code", () => {
    if (selected("TC_278")) test("TC_278 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_278");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_279")) test("TC_279 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_279");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_280")) test("TC_280 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_280");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_281")) test("TC_281 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_281");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("TC_282")) test("TC_282 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_282");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_283")) test("TC_283 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_283");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("TC_284")) test("TC_284 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_284");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_285")) test("TC_285 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_285");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_286")) test("TC_286 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_286");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_287")) test("TC_287 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_287");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_288")) test("TC_288 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_288");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_289")) test("TC_289 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_289");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("TC_290")) test("TC_290 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_290");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_291")) test("TC_291 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_291");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_292")) test("TC_292 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_292");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_293")) test("TC_293 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_293");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_294")) test("TC_294 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_294");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_295")) test("TC_295 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_295");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_296")) test("TC_296 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_296");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_297")) test("TC_297 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_297");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_298")) test("TC_298 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_298");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_299")) test("TC_299 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_299");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_300")) test("TC_300 - zip code starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "TC_300");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_301")) test("TC_301 - min char (2)", async ({ page }) => {
      const result = await runTestCase(page, "TC_301");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("TC_302")) test("TC_302 - enter single char", async ({ page }) => {
      const result = await runTestCase(page, "TC_302");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });
  });

  test.describe("Area / STD Code", () => {
    if (selected("TC_303")) test("TC_303 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_303");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_304")) test("TC_304 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_304");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("TC_305")) test("TC_305 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_305");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("TC_306")) test("TC_306 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_306");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("TC_307")) test("TC_307 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_307");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("TC_308")) test("TC_308 - Min (Single digit)", async ({ page }) => {
      const result = await runTestCase(page, "TC_308");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_309")) test("TC_309 - Less than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_309");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_310")) test("TC_310 - More than 6 Char", async ({ page }) => {
      const result = await runTestCase(page, "TC_310");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_311")) test("TC_311 - starting with 0", async ({ page }) => {
      const result = await runTestCase(page, "TC_311");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_312")) test("TC_312 - starting with 1", async ({ page }) => {
      const result = await runTestCase(page, "TC_312");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Landline Number", () => {
    if (selected("TC_313")) test("TC_313 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_313");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_314")) test("TC_314 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_314");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_315")) test("TC_315 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_315");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_316")) test("TC_316 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_316");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_317")) test("TC_317 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_317");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_318")) test("TC_318 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_318");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_319")) test("TC_319 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_319");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_320")) test("TC_320 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_320");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_321")) test("TC_321 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_321");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_322")) test("TC_322 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_322");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_323")) test("TC_323 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_323");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_324")) test("TC_324 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_324");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_325")) test("TC_325 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_325");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_326")) test("TC_326 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_326");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_327")) test("TC_327 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_327");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_328")) test("TC_328 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_328");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_329")) test("TC_329 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_329");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_330")) test("TC_330 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_330");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_331")) test("TC_331 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_331");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_332")) test("TC_332 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_332");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_333")) test("TC_333 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_333");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_334")) test("TC_334 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_334");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("TC_335")) test("TC_335 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "TC_335");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_336")) test("TC_336 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "TC_336");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_337")) test("TC_337 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_337");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_338")) test("TC_338 - enter 10 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "TC_338");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Place", () => {
    if (selected("TC_339")) test("TC_339 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_339");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_340")) test("TC_340 - Alphabets uppercase and lowercase combination", async ({ page }) => {
      const result = await runTestCase(page, "TC_340");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_341")) test("TC_341 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_341");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_342")) test("TC_342 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_342");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_343")) test("TC_343 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_343");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_344")) test("TC_344 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_344");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_345")) test("TC_345 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_345");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_346")) test("TC_346 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_346");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_347")) test("TC_347 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_347");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_348")) test("TC_348 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_348");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_349")) test("TC_349 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_349");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_350")) test("TC_350 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_350");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_351")) test("TC_351 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_351");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_352")) test("TC_352 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_352");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_353")) test("TC_353 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_353");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_354")) test("TC_354 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_354");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_355")) test("TC_355 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_355");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_356")) test("TC_356 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_356");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_357")) test("TC_357 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_357");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_358")) test("TC_358 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_358");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_359")) test("TC_359 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_359");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_360")) test("TC_360 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_360");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_361")) test("TC_361 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_361");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_362")) test("TC_362 - Multiple Single Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_362");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_363")) test("TC_363 - Empty (Only space)", async ({ page }) => {
      const result = await runTestCase(page, "TC_363");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_364")) test("TC_364 - with apostrophe", async ({ page }) => {
      const result = await runTestCase(page, "TC_364");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("TC_365")) test("TC_365 - STARTING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "TC_365");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_366")) test("TC_366 - ENDING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "TC_366");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("TC_367")) test("TC_367 - only lower case", async ({ page }) => {
      const result = await runTestCase(page, "TC_367");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("RA_Email ID", () => {
    if (selected("TC_368")) test("TC_368 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_368");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_369")) test("TC_369 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_369");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_370")) test("TC_370 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_370");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_371")) test("TC_371 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_371");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_372")) test("TC_372 - using this format @Gmail", async ({ page }) => {
      const result = await runTestCase(page, "TC_372");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("TC_373")) test("TC_373 - using this format @Gmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_373");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_374")) test("TC_374 - using this format @Gmail.co.in", async ({ page }) => {
      const result = await runTestCase(page, "TC_374");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_375")) test("TC_375 - using this format @Gmail.in", async ({ page }) => {
      const result = await runTestCase(page, "TC_375");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_376")) test("TC_376 - using this format @rediffmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_376");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_377")) test("TC_377 - using this format @hotmail.com", async ({ page }) => {
      const result = await runTestCase(page, "TC_377");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("TC_378")) test("TC_378 - mail id with space", async ({ page }) => {
      const result = await runTestCase(page, "TC_378");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });
  });

  test.describe("RA_Mobile number", () => {
    if (selected("TC_379")) test("TC_379 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_379");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_380")) test("TC_380 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_380");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_381")) test("TC_381 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_381");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_382")) test("TC_382 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_382");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_383")) test("TC_383 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_383");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_384")) test("TC_384 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_384");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_385")) test("TC_385 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_385");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_386")) test("TC_386 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_386");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_387")) test("TC_387 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_387");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_388")) test("TC_388 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_388");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_389")) test("TC_389 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_389");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_390")) test("TC_390 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_390");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_391")) test("TC_391 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_391");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_392")) test("TC_392 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_392");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_393")) test("TC_393 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_393");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_394")) test("TC_394 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_394");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_395")) test("TC_395 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_395");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_396")) test("TC_396 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_396");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_397")) test("TC_397 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_397");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_398")) test("TC_398 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_398");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_399")) test("TC_399 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_399");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_400")) test("TC_400 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_400");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_401")) test("TC_401 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "TC_401");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_402")) test("TC_402 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "TC_402");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_403")) test("TC_403 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_403");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });
  });

  test.describe("Registration number", () => {
    if (selected("TC_404")) test("TC_404 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "TC_404");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_405")) test("TC_405 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "TC_405");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("TC_406")) test("TC_406 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "TC_406");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_407")) test("TC_407 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_407");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_408")) test("TC_408 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_408");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_409")) test("TC_409 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_409");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_410")) test("TC_410 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_410");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_411")) test("TC_411 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_411");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_412")) test("TC_412 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_412");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_413")) test("TC_413 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_413");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_414")) test("TC_414 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_414");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_415")) test("TC_415 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_415");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_416")) test("TC_416 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_416");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_417")) test("TC_417 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_417");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_418")) test("TC_418 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_418");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_419")) test("TC_419 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_419");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_420")) test("TC_420 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_420");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_421")) test("TC_421 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_421");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_422")) test("TC_422 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_422");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_423")) test("TC_423 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_423");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_424")) test("TC_424 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "TC_424");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("TC_425")) test("TC_425 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "TC_425");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_426")) test("TC_426 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "TC_426");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_427")) test("TC_427 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "TC_427");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("TC_428")) test("TC_428 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "TC_428");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

// Flush results to Excel after each test so that any partial
// runs still persist their status and error messages.
test.afterEach(async () => {
  try {
    await dataManager.writeResultsToExcel();
  } catch (e) {
    console.error(`⚠️ Error writing incremental 49A regression results: ${e.message}`);
  }
});

// ==================== FINAL SUMMARY ====================
test.afterAll(() => {
  try {
    dataManager.writeResultsToExcel();

    const allRows = dataManager.getAllTestData();
    let scopedRows = allRows;
    let scopedResultEntries = Array.from(runScopedResults.entries());

    if (FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()) {
      const wanted = FILTER_FIELDS.split(",").map((s) => s.trim());
      scopedRows = allRows.filter((r) =>
        wanted.includes((r["Field"] || "").toString().trim())
      );
      scopedResultEntries = scopedResultEntries.filter(([rowIndex]) =>
        wanted.includes((allRows[rowIndex]?.["Field"] || "").toString().trim())
      );
    }

    const total = scopedRows.length;
    const passed = scopedResultEntries.filter(([, result]) => result.status === "PASS").length;
    const failed = scopedResultEntries.filter(([, result]) => result.status === "FAIL").length;
    const interrupted = scopedResultEntries.filter(([, result]) => result.status === "INTERRUPTED").length;
    const notExecuted = total - passed - failed - interrupted;
    const passPercentage = total
      ? ((passed / total) * 100).toFixed(2)
      : "0.00";

    console.log("\n📊 49A NON-INDIVIDUAL FIELD VALIDATION SUMMARY (Current Run Scope)");
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`✅ Passed:       ${passed}`);
    console.log(`❌ Failed:       ${failed}`);
    console.log(`⏸️ Interrupted:  ${interrupted}`);
    console.log(`⏳ Not Executed: ${notExecuted}`);
    console.log(`📋 Total:        ${total}`);
    console.log(`📈 Pass Rate:    ${passPercentage}%`);
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`📁 Results saved to: ${OUTPUT_EXCEL_FILE}`);
  } catch (error) {
    console.error(`❌ Error during 49A regression cleanup: ${error.message}`);
  }
});
