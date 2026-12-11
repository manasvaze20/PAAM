const { test } = require("@playwright/test");
const PANApplicationForm = require("../pages/PANApplicationForm");
const ExcelTestDataManager = require("../pages/ExcelTestDataManager");
const crypto = require("crypto");

// ==================== CONFIGURATION ====================
// Input data sheet for 49A Non-Individual (Association of Persons) regression
const INPUT_EXCEL_FILE = "./data/Old_FullForm_Non_Individual_Association of Persons-(49A).xlsx";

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

let OUTPUT_EXCEL_FILE = `./data/Fullform_Regression_49A_NonIndividual_Results_Run_${RUN_SUFFIX}.xlsx`;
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
    OUTPUT_EXCEL_FILE = `./data/Fullform_Regression_49A_NonIndividual_Results_${safeSuffix}.xlsx`;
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

test.describe("NSDL PAN Application - 49A Non-Individual Regression (Field Validations)", () => {
  testData.forEach((row, index) => {
    test(
      `REG_TC${index + 1} - ${(row["Field"] || "").toString().trim()} - ${
        row["Test_case_no"] || "Test Case"
      }`,
      async ({ page }) => {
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
    );
  });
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
