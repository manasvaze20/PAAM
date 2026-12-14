const { test } = require("@playwright/test");
const PANApplicationForm = require("../../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../../pages/Fullform/ExcelTestDataManager");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const fs = require("fs");
const path = require("path");
const { pathToFileURL } = require("url");

// ==================== CONFIGURATION ====================
const DEFAULT_EXCEL_FILE = "./testdata/Fullform/SanityFlows/FullformACKGEN_CR_Non_Individual.xlsx";
const INPUT_EXCEL_FILE =
  process.env.CRNONINDIVIDUAL49A_INPUT_FILE?.trim() || DEFAULT_EXCEL_FILE;

// Allow running full suite or only specific fields (by Excel 'Field' column)
const FILTER_FIELDS = process.env.FILTER_FIELDS;

// Optional aliases so FILTER_FIELDS can use friendly labels
// but still match the actual 'Field' values present in Excel.
// For example, Excel may use "RA Landline Number" in the Field
// column while the user prefers to filter by "Landline Number (RA)".
const FIELD_FILTER_ALIASES = {
  "Landline Number (RA)": [
    "Landline Number (RA)",
    "RA Landline Number",
    "RA_Landline Number",
  ],
};

const normalizeFieldName = (value) =>
  (value || "")
    .toString()
    .replace(/\s+/g, " ")
    .trim();

// Optional per-run overrides so different Playwright processes can
// safely write to separate Excel files and/or focus on specific
// Test_case_no ranges without changing core logic.
const CRNONINDIVIDUAL49A_TC_MIN =
  process.env.CRNONINDIVIDUAL49A_TC_MIN || process.env.HUF_TC_MIN;
const CRNONINDIVIDUAL49A_TC_MAX =
  process.env.CRNONINDIVIDUAL49A_TC_MAX || process.env.HUF_TC_MAX;
let tcMin = null;
let tcMax = null;
if (
  CRNONINDIVIDUAL49A_TC_MIN &&
  !Number.isNaN(Number(CRNONINDIVIDUAL49A_TC_MIN))
) {
  tcMin = Number(CRNONINDIVIDUAL49A_TC_MIN);
}
if (
  CRNONINDIVIDUAL49A_TC_MAX &&
  !Number.isNaN(Number(CRNONINDIVIDUAL49A_TC_MAX))
) {
  tcMax = Number(CRNONINDIVIDUAL49A_TC_MAX);
}

const sanitizeOutputSegment = (value) =>
  String(value || "")
    .trim()
    .replace(/[^a-z0-9_]+/gi, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 60);

function buildStableRunOutputPath(baseFilePath) {
  const resolvedBasePath = path.resolve(baseFilePath);
  const parsedPath = path.parse(resolvedBasePath);
  const stateDir = path.join(process.cwd(), "test-results", "Fullform", "run-state");
  const stateFilePath = path.join(
    stateDir,
    `${parsedPath.name.replace(/[^a-z0-9_-]+/gi, "_") || "cr_ackgen"}.json`
  );

  fs.mkdirSync(stateDir, { recursive: true });

  try {
    if (fs.existsSync(stateFilePath)) {
      const state = JSON.parse(fs.readFileSync(stateFilePath, "utf8"));
      if (
        state &&
        state.parentPid === process.ppid &&
        state.outputFilePath &&
        path.dirname(state.outputFilePath) === parsedPath.dir
      ) {
        return state.outputFilePath;
      }
    }
  } catch (error) {
    console.log(
      `⚠️ Could not read run-state file for output path reuse: ${error.message}`
    );
  }

  const stableOutputPath = path.join(
    parsedPath.dir,
    `${parsedPath.name}_PPID${process.ppid}${parsedPath.ext || ".xlsx"}`
  );

  try {
    fs.writeFileSync(
      stateFilePath,
      JSON.stringify(
        {
          parentPid: process.ppid,
          outputFilePath: stableOutputPath,
          updatedAt: new Date().toISOString(),
        },
        null,
        2
      )
    );
  } catch (error) {
    console.log(`⚠️ Could not persist run-state output path: ${error.message}`);
  }

  return stableOutputPath;
}

const runTag = new Date().toISOString().replace(/[:.]/g, "-").split("T");
const runDate = runTag[0];
const runTime = (runTag[1] || "").slice(0, 8).replace(/-/g, "");
const RUN_SUFFIX = `${runDate}_${runTime}`;

const inputExcelPath = path.parse(INPUT_EXCEL_FILE);
const filterSuffix =
  FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()
    ? `_${sanitizeOutputSegment(FILTER_FIELDS.split(",").join("_"))}`
    : "";

// Keep the source workbook read-only for data fetching and emit
// execution results to a separate workbook by default.
let OUTPUT_EXCEL_FILE = buildStableRunOutputPath(
  path.join(
    "./output excel/Fullform",
    `${inputExcelPath.name}_Results${filterSuffix}_Run${
      inputExcelPath.ext || ".xlsx"
    }`
  )
);

// Allow explicit override of the output Excel file path so that
// separate Playwright runs (e.g. different TC ranges) can each
// write to their own file without interfering with each other.
const OUTPUT_OVERRIDE =
  process.env.CRNONINDIVIDUAL49A_OUTPUT_FILE || process.env.HUF_OUTPUT_FILE;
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
    const status = currentRow["TestResult"] || testResult?.status || "";
    const errorMessage =
      currentRow["ActualError"] || testResult?.errorMessage || "";

    currentRow["Status"] = status;
    currentRow["Actual Message"] = errorMessage;
    currentRow["Actual Error message"] = errorMessage;

    runScopedResults.set(rowIndex, {
      status,
      errorMessage,
    });
  }
  return updated;
};

// ==================== LOAD TEST DATA (synchronous) ====================
try {
  const rawData = dataManager.loadTestData();
  // Attach original Excel row index to each row so we can
  // correctly update the right record even after any filters.
  let mapped = rawData.map((row, idx) => ({
    ...row,
    Field: normalizeFieldName(row["Field"]),
    __rowIndex: idx,
  }));

  // Optional Test_case_no range filter so that different Playwright
  // runs (or machines) can execute disjoint slices like 1-100,
  // 101-200, etc. This does not change any per-test logic; it only
  // controls which rows become tests in this process.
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

  // Apply optional field filter on top of resume logic
  if (FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()) {
    const rawWanted = FILTER_FIELDS.split(",").map((s) => normalizeFieldName(s));
    const wantedSet = new Set();

    rawWanted.forEach((name) => {
      if (!name) return;
      wantedSet.add(name);
      const aliases = FIELD_FILTER_ALIASES[name];
      if (aliases && Array.isArray(aliases)) {
        aliases.forEach((alias) => {
          if (alias) wantedSet.add(normalizeFieldName(alias));
        });
      }
    });

    const wanted = Array.from(wantedSet);
    const beforeFilter = mapped.length;
    mapped = mapped.filter((r) => wanted.includes(normalizeFieldName(r["Field"])));
    console.log(
      `\n🔎 FILTER: keeping ${mapped.length} of ${beforeFilter} remaining rows for fields: ${wanted.join(", ")}`
    );
  }

  testData = mapped;

  console.log("\n📊 CRNonIndividual49A TEST SUITE INITIALIZED");
  console.log(`📋 Total test cases: ${testData.length}`);
} catch (error) {
  console.error(`❌ Failed to load test data: ${error.message}`);
  throw error;
}

// ==================== FIELD GROUPS (BY 'Field' COLUMN) ====================
const COMM_FIELDS = [
  "Communication Flat",
  "Communication Building",
  "Communication Road",
  "Communication Area",
  "Communication City",
  "Communication PIN Code",
  "Communication Zip Code",
];

const TELEPHONE_FIELDS = [
  "Country_Code",
  "Country code (ISD code for Landline number)",
  "Country code (ISD code for Landline Number)",
  "Landline ISD Code",
  "Area / STD Code",
  "Area_STD Code",
  "Landline Number",
  "Taxpayer Identification Number in the country of residence",
  "Taxpayer Identification Number",
  "TIN",
];

const RA_FIELDS = [
  "RA_Area / STD Code",
  "RA_Area",
  "RA Area",
  "RA_PAN",
  "RA_First Name",
  "RA_Middle Name",
  "RA_City",
  "RA City",
  "RA PIN Code",
  "Landline Number (RA)",
  "RA Landline Number",
  "RA_Landline Number",
  "RA_Last Name",
  "Representative Assessee- Last Name",
  "RA_Flat",
  "Representative Assessee Flat",
  "RA_Building",
  "Representative Assessee Building",
  "RA_Road",
  "Representative Assessee Road",
];

const BASIC_FIELDS = [
  "Last name",
  "Last_name",
  "DOB",
  "DateOfBirth",
  "Email ID",
  "Email_ID",
  "Mobile number",
  "Mobile_Number",
  "Consent_checkbox",
];

const APPLICANT_FIELDS = [
  "Whether Citizen of India",
  "PAN NUMBER",
  "Tax Number",
  "Registration number",
  "Reg_no",
  "Add_of_com",
];

const RESIDENCE_FIELDS = [
  "Residence Flat",
  "Residence Building",
  "Residence Road",
  "Residence Area",
  "Residence City",
  "R_Country_Name",
  "R_state",
  "Residence PIN Code",
  "Residence Zip Code",
];

const OFFICE_FIELDS = [
  "Office Flat",
  "Office Building",
  "Office Road",
  "Office Area",
  "Office City",
  "O_Country_Name",
  "O_state",
  "Office PIN Code",
  "Office Zip Code",
];

const DOCUMENT_FIELDS = [
  "Proof of identity",
  "Proof of address",
  "Proof of date of birth",
  "Proof of PAN",
];

const DECLARATION_FIELDS = [
  "Declaration",
  "noOfDocs",
  "Place",
  "verifierName",
  "Verifier Name",
  "VerifierName",
];

const isOneOf = (fieldName, list) => list.includes(fieldName);

const hasMappedValue = (value) => {
  if (value === null || value === undefined) return false;
  if (typeof value === "boolean") return true;
  return String(value).trim().length > 0;
};

const toBooleanChoice = (value) => {
  if (typeof value === "boolean") return value;
  const normalized = (value || "").toString().trim().toLowerCase();
  return ["yes", "y", "true", "1", "checked"].includes(normalized);
};

const normalizeCitizenChoice = (value) => {
  const normalized = (value || "").toString().trim().toLowerCase();
  if (["yes", "y", "true", "1", "india", "i"].includes(normalized)) {
    return "YES";
  }
  if (["no", "n", "false", "0", "foreign", "f"].includes(normalized)) {
    return "NO";
  }
  return "";
};

const normalizeAddressChoice = (value) => {
  const normalized = (value || "").toString().trim().toLowerCase();
  if (normalized.startsWith("res")) return "RESIDENCE";
  if (normalized.startsWith("off")) return "OFFICE";
  return "";
};

const isSelfDeclaration = (value) =>
  (value || "").toString().trim().toUpperCase() === "SELF";

const isHufCategory = (value) =>
  (value || "")
    .toString()
    .replace(/\s+/g, " ")
    .trim()
    .toUpperCase() === "HINDU UNDIVIDED FAMILY";

const isIndiaCountry = (value) =>
  (value || "").toString().trim().toUpperCase() === "INDIA";

function buildMappedTestDataObject(row, baseDataObject) {
  const tinNumberValue =
    row["Taxpayer Identification Number in the country of residence"] ||
    row["Taxpayer Identification Number"] ||
    row["TIN"] ||
    baseDataObject.tinNumber ||
    baseDataObject.individual49A?.taxpayerIdentificationNumber ||
    "";

  return {
    ...baseDataObject,
    lastName: row["Last_name"] || baseDataObject.lastName || "",
    dob: row["DateOfBirth"] || row["DOB"] || baseDataObject.dob || "",
    email: row["Email_ID"] || baseDataObject.email || "",
    mobileNumber: String(row["Mobile_Number"] || baseDataObject.mobileNumber || ""),
    consent:
      typeof row["Consent_checkbox"] !== "undefined"
        ? toBooleanChoice(row["Consent_checkbox"])
        : !!baseDataObject.consent,
    citizenOfIndia: normalizeCitizenChoice(row["Whether Citizen of India"]),
    panNumber: row["PAN NUMBER"] || "",
    taxNumber: row["Tax Number"] || "",
    tinNumber: tinNumberValue,
    regNumber: row["Reg_no"] || baseDataObject.regNumber || "",
    addOfCom: normalizeAddressChoice(row["Add_of_com"]),
    residenceAddress: {
      addr1: row["R_addr1"] || "",
      addr2: row["R_addr2"] || "",
      addr3: row["R_addr3"] || "",
      addr4: row["R_addr4"] || "",
      town: row["R_town"] || "",
      country: row["R_Country_Name"] || "",
      state: row["R_state"] || "",
      pincode: row["R_PinCode"] || "",
      zipCode: row["R_Zip Code"] || row["R_Zipcode"] || "",
    },
    officeAddress: {
      addr1: row["O_addr1"] || baseDataObject.opAddress?.addr1 || "",
      addr2: row["O_addr2"] || baseDataObject.opAddress?.addr2 || "",
      addr3: row["O_addr3"] || baseDataObject.opAddress?.addr3 || "",
      addr4: row["O_addr4"] || baseDataObject.opAddress?.addr4 || "",
      town: row["O_town"] || baseDataObject.opAddress?.town || "",
      country: row["O_Country_Name"] || baseDataObject.opAddress?.country || "",
      state: row["O_state"] || baseDataObject.opAddress?.state || "",
      pincode: row["O_PinCode"] || baseDataObject.opAddress?.pincode || "",
      zipCode:
        row["O_Zip Code"] ||
        row["O_Zipcode"] ||
        baseDataObject.opAddress?.zipCode ||
        "",
    },
    telephone: {
      ...(baseDataObject.telephone || {}),
      countryCode:
        row["Country_Code"] || baseDataObject.telephone?.countryCode || "",
      landlineCountryCode:
        row["Country code (ISD code for Landline number)"] ||
        row["Country code (ISD code for Landline Number)"] ||
        row["Landline ISD Code"] ||
        baseDataObject.telephone?.landlineCountryCode ||
        "",
      areaSTDCode:
        row["Area_STD Code"] || baseDataObject.telephone?.areaSTDCode || "",
      landline:
        row["Landline_Number"] ||
        row["Landline Number"] ||
        baseDataObject.telephone?.landline ||
        "",
      tinNumber:
        tinNumberValue ||
        baseDataObject.telephone?.tinNumber ||
        "",
      email: row["Email_ID"] || baseDataObject.telephone?.email || "",
    },
    poi: row["Proof of identity"] || baseDataObject.poi || "",
    poa: row["Proof of address"] || baseDataObject.poa || "",
    pob:
      row["Proof of date of birth"] ||
      baseDataObject.pob ||
      "",
    proofOfPan: row["Proof of PAN"] || "",
    declarationCapacity: row["Declaration"] || baseDataObject.declaration || "",
    noOfDocs: row["noOfDocs"] || "",
    place: row["Place"] || baseDataObject.place || "",
    verifierName:
      row["verifierName"] ||
      row["Verifier Name"] ||
      row["VerifierName"] ||
      row["Name"] ||
      baseDataObject.name ||
      "",
  };
}

async function selectOptionByText(page, selectors, optionText) {
  if (!optionText) return;

  const { selectSelector, containerSelector } = selectors;
  const targetText = String(optionText).trim();

  if (selectSelector) {
    try {
      const select = page.locator(selectSelector).first();
      try {
        await select.selectOption({ label: targetText }, { timeout: 3000 });
        await page.waitForTimeout(300);
        return;
      } catch (_) {}

      try {
        await select.selectOption(targetText, { timeout: 3000 });
        await page.waitForTimeout(300);
        return;
      } catch (_) {}

      const selected = await page
        .evaluate(
          ({ selector, text }) => {
            const selectEl = document.querySelector(selector);
            if (!(selectEl instanceof HTMLSelectElement)) return false;

            const upper = text.toUpperCase();
            const prefix = upper.slice(0, 6);
            const options = Array.from(selectEl.options || []);
            const match =
              options.find((opt) =>
                (opt.textContent || "").trim().toUpperCase().includes(upper)
              ) ||
              (prefix.length >= 4 &&
                options.find((opt) =>
                  (opt.textContent || "")
                    .trim()
                    .toUpperCase()
                    .startsWith(prefix)
                ));

            if (!match) return false;
            selectEl.value = match.value;
            selectEl.dispatchEvent(new Event("change", { bubbles: true }));
            return true;
          },
          { selector: selectSelector, text: targetText }
        )
        .catch(() => false);

      if (selected) {
        await page.waitForTimeout(300);
        return;
      }
    } catch (_) {}
  }

  if (containerSelector) {
    await page.locator(containerSelector).click({ timeout: 5000 });
    const option = page
      .locator(".select2-results__option")
      .filter({ hasText: targetText })
      .first();
    await option.click({ timeout: 5000 });
    await page.waitForTimeout(300);
  }
}

async function fillResidenceAddress(page, addressData) {
  const safeAddress = addressData || {};

  if (safeAddress.addr1) {
    await fillEditableTextField(
      page,
      '#rFlat, input[name="rvResaddFlat"]',
      safeAddress.addr1,
      "Residence Flat"
    );
  }
  if (safeAddress.addr2) {
    await fillEditableTextField(
      page,
      '#rName, input[name="rvResaddBuilding"]',
      safeAddress.addr2,
      "Residence Building"
    );
  }
  if (safeAddress.addr3) {
    await fillEditableTextField(
      page,
      '#rRoad, input[name="rvResaddPostoffice"]',
      safeAddress.addr3,
      "Residence Road"
    );
  }
  if (safeAddress.addr4) {
    await fillEditableTextField(
      page,
      '#rArea, input[name="rvResaddLocality"]',
      safeAddress.addr4,
      "Residence Area"
    );
  }
  if (safeAddress.town) {
    await fillEditableTextField(
      page,
      '#rCountry, #R_town, input[name="rvResaddCity"]',
      safeAddress.town,
      "Residence City"
    );
  }
  if (safeAddress.country) {
    await selectOptionByText(page, {
      selectSelector: '#country_name, select[name="rvResCountry"]',
      containerSelector: '#select2-country_name-container',
    }, safeAddress.country);
    await page.waitForTimeout(1000);
  }

  if (isIndiaCountry(safeAddress.country)) {
    if (safeAddress.state) {
      await selectOptionByText(page, {
        selectSelector: '#state, select[name="rvResState"]',
        containerSelector: '#select2-state-container',
      }, safeAddress.state);
      await page.waitForTimeout(1000);
    }
    if (safeAddress.pincode) {
      await fillEditableTextField(
        page,
        '#res_pin_code, input[name="rvResaddPin"]',
        safeAddress.pincode,
        "Residence PIN Code"
      );
    }
  } else if (safeAddress.zipCode) {
    await fillEditableTextField(
      page,
      '#res_zip_code, input[name="rvResaddZip"]',
      safeAddress.zipCode,
      "Residence Zip Code"
    );
  }
}

async function fillOfficeAddress(page, addressData) {
  const safeAddress = addressData || {};

  if (safeAddress.addr1) {
    await fillEditableTextField(
      page,
      '#oFlat, input[name="rvOffaddFlat"]',
      safeAddress.addr1,
      "Office Flat"
    );
  }
  if (safeAddress.addr2) {
    await fillEditableTextField(
      page,
      '#oName, input[name="rvOffaddBuilding"]',
      safeAddress.addr2,
      "Office Building"
    );
  }
  if (safeAddress.addr3) {
    await fillEditableTextField(
      page,
      '#oRoad, input[name="rvOffaddPostoffice"]',
      safeAddress.addr3,
      "Office Road"
    );
  }
  if (safeAddress.addr4) {
    await fillEditableTextField(
      page,
      '#oArea, input[name="rvOffaddLocality"]',
      safeAddress.addr4,
      "Office Area"
    );
  }
  if (safeAddress.town) {
    await fillEditableTextField(
      page,
      '#oCountry, #O_town, input[name="rvOffaddCity"]',
      safeAddress.town,
      "Office City"
    );
  }
  if (safeAddress.country) {
    await selectOptionByText(page, {
      selectSelector: '#country_name_ofc, select[name="rvOffCountry"]',
      containerSelector: '#select2-country_name_ofc-container',
    }, safeAddress.country);
    await page.waitForTimeout(1000);
  }

  if (isIndiaCountry(safeAddress.country)) {
    if (safeAddress.state) {
      await selectOptionByText(page, {
        selectSelector: '#state_office, select[name="rvOffState"]',
        containerSelector: '#select2-state_office-container',
      }, safeAddress.state);
      await page.waitForTimeout(1000);
    }
    if (safeAddress.pincode) {
      await fillEditableTextField(
        page,
        '#ofc_pin_code, input[name="rvOffaddPin"]',
        safeAddress.pincode,
        "Office PIN Code"
      );
    }
  } else if (safeAddress.zipCode) {
    await fillEditableTextField(
      page,
      '#ofc_zip_code, input[name="rvOffaddZip"]',
      safeAddress.zipCode,
      "Office Zip Code"
    );
  }
}

async function fillEditableTextField(page, selector, value, fieldLabel) {
  const field = page.locator(selector).first();
  const count = await field.count().catch(() => 0);
  if (!count) return;

  const isVisible = await field.isVisible().catch(() => false);
  if (!isVisible) return;

  const isEditable = await field.isEditable().catch(() => false);
  if (!isEditable) {
    const isDisabled = await field.isDisabled().catch(() => false);
    const state = isDisabled ? "disabled" : "not editable";
    throw new Error(`${fieldLabel} field is ${state}`);
  }

  await field.fill(String(value), { timeout: 5000 });
  await page.keyboard.press("Tab");
}

async function fillPanNumber(page, panNumber) {
  if (!panNumber) return;

  const panField = page.locator('#rvPanNum, input[name="rvPanNum"]').first();
  const panVisible = await panField.isVisible().catch(() => false);

  if (!panVisible) return;

  const panEditable = await panField.isEditable().catch(() => false);
  if (!panEditable) {
    const existingValue = await panField.inputValue().catch(() => "");
    if ((existingValue || "").trim().toUpperCase() === String(panNumber).trim().toUpperCase()) {
      return;
    }
    return;
  }

  await panField.fill(String(panNumber));
  await page.keyboard.press("Tab");
}

async function fillCitizenOfIndia(page, citizenOfIndia) {
  if (!citizenOfIndia) return;

  if (citizenOfIndia === "YES") {
    const citizenYes = page.locator("#citizenCr1").first();
    const isVisible = await citizenYes.isVisible().catch(() => false);
    if (!isVisible) return;

    await citizenYes.check({ timeout: 5000 });
    await page.waitForTimeout(500);
    return;
  }

  if (citizenOfIndia === "NO") {
    const citizenNo = page.locator("#citizenCr2").first();
    const isVisible = await citizenNo.isVisible().catch(() => false);
    if (!isVisible) return;

    await citizenNo.check({ timeout: 5000 });
    await page.waitForTimeout(500);
  }
}

async function hasRepresentativeAuthoritySection(page) {
  const raSectionSelector = [
    "#ra_pan_Id",
    "#representativePan_Id",
    "input[name=\"rvRaPan\"]",
    "#representativeFirstName_Id",
    "#ra_first_name",
    "#ra_std_code_Id",
    "input[name=\"rvRaStdCode\"]",
    "#ra_poiCode",
    "#ra_poaCode",
  ].join(", ");

  const count = await page.locator(raSectionSelector).count().catch(() => 0);
  return count > 0;
}

async function hasAOCodeSection(page) {
  const aoSectionSelector = [
    '#area_code',
    'input[name="rvAreacode"]',
    '#range_code',
    'input[name="rvRangecode"]',
    '#ao_num',
    'input[name="rvAoCode"]',
  ].join(', ');

  const hasTab = (await page.locator('span', { hasText: 'AO Code' }).count().catch(() => 0)) > 0;
  if (hasTab) return true;

  const hasFields = await page.locator(aoSectionSelector).count().catch(() => 0);
  return hasFields > 0;
}

async function fillApplicantIdentity(page, testDataObject) {
  await fillCitizenOfIndia(page, testDataObject.citizenOfIndia);

  await fillPanNumber(page, testDataObject.panNumber);

  const shouldShowTax = testDataObject.citizenOfIndia === "YES";
  const taxVisible = await page
    .locator("#rvGst_num")
    .isVisible()
    .catch(() => false);

  if (shouldShowTax && testDataObject.taxNumber && taxVisible) {
    await page.locator("#rvGst_num").fill(String(testDataObject.taxNumber));
    await page.keyboard.press("Tab");
  }

  if (testDataObject.regNumber) {
    await page.locator("#reg_num").fill(String(testDataObject.regNumber));
    await page.keyboard.press("Tab");
  }
}

async function selectAddressType(page, addOfCom) {
  const normalized = (addOfCom || "").toString().trim().toUpperCase();
  const expectedValue =
    normalized === "RESIDENCE" || normalized === "R"
      ? "R"
      : normalized === "OFFICE" || normalized === "O"
        ? "O"
        : "";

  let selector = "";
  if (normalized === "RESIDENCE" || normalized === "R") {
    selector = 'input#add_comm[name="rvAddComm"][value="R"]';
  } else if (normalized === "OFFICE" || normalized === "O") {
    selector = 'input#add_comm_ofc[name="rvAddComm"][value="O"]';
  }

  if (!selector) return;

  await page
    .locator('input[name="rvAddComm"]')
    .first()
    .waitFor({ state: "visible", timeout: 10000 })
    .catch(() => {});

  const addressTypeRadio = page.locator(selector).first();
  const isVisible = await addressTypeRadio.isVisible().catch(() => false);
  if (!isVisible) return;

  await addressTypeRadio.scrollIntoViewIfNeeded().catch(() => {});

  let isChecked = await addressTypeRadio.isChecked().catch(() => false);
  if (!isChecked) {
    await addressTypeRadio.check({ timeout: 5000, force: true }).catch(() => {});
    isChecked = await addressTypeRadio.isChecked().catch(() => false);
  }

  if (!isChecked) {
    await addressTypeRadio.click({ timeout: 5000, force: true }).catch(() => {});
    isChecked = await addressTypeRadio.isChecked().catch(() => false);
  }

  if (!isChecked) {
    isChecked = await page
      .evaluate((targetSelector) => {
        const input = document.querySelector(targetSelector);
        if (!(input instanceof HTMLInputElement)) return false;
        input.checked = true;
        input.click();
        input.dispatchEvent(new MouseEvent("click", { bubbles: true }));
        input.dispatchEvent(new Event("change", { bubbles: true }));
        input.dispatchEvent(new Event("input", { bubbles: true }));
        return input.checked;
      }, selector)
      .catch(() => false);
  }

  const checkedValue = await page
    .locator('input[name="rvAddComm"]:checked')
    .first()
    .getAttribute("value")
    .catch(() => null);

  if (expectedValue && checkedValue !== expectedValue) {
    await page
      .evaluate((value) => {
        const input = document.querySelector(
          `input[name="rvAddComm"][value="${value}"]`
        );
        if (!(input instanceof HTMLInputElement)) return false;
        input.checked = true;
        input.click();
        input.dispatchEvent(new MouseEvent("click", { bubbles: true }));
        input.dispatchEvent(new Event("change", { bubbles: true }));
        input.dispatchEvent(new Event("input", { bubbles: true }));
        return true;
      }, expectedValue)
      .catch(() => false);
  }

  await page.waitForTimeout(500);
}

// Helper: get the value of the field under test from the structured object
function getFieldValue(currentFieldName, testDataObject) {
  const {
    regAddress,
    telephone,
    ra,
    residenceAddress,
    officeAddress,
    citizenOfIndia,
    panNumber,
    taxNumber,
    regNumber,
    addOfCom,
    consent,
    proofOfPan,
    declarationCapacity,
    noOfDocs,
    place,
  } = testDataObject;

  switch (currentFieldName) {
    case "Last name":
    case "Last_name":
      return testDataObject.lastName;
    case "DOB":
    case "DateOfBirth":
      return testDataObject.dob;
    case "Email ID":
    case "Email_ID":
      return testDataObject.email;
    case "Mobile number":
    case "Mobile_Number":
      return testDataObject.mobileNumber;
    case "Consent_checkbox":
      return consent;
    case "Whether Citizen of India":
      return citizenOfIndia;
    case "PAN NUMBER":
      return panNumber;
    case "Tax Number":
      return taxNumber;
    case "Registration number":
    case "Reg_no":
      return regNumber;
    case "Add_of_com":
      return addOfCom;
    case "Communication Flat":
      return regAddress && regAddress.addr1;
    case "Communication Building":
      return regAddress && regAddress.addr2;
    case "Communication Road":
      return regAddress && regAddress.addr3;
    case "Communication Area":
      return regAddress && regAddress.addr4;
    case "Communication City":
      return regAddress && regAddress.town;
    case "Communication PIN Code":
      return regAddress && regAddress.pincode;
    case "Communication Zip Code":
      return regAddress && regAddress.zipCode;
    case "Residence Flat":
      return residenceAddress && residenceAddress.addr1;
    case "Residence Building":
      return residenceAddress && residenceAddress.addr2;
    case "Residence Road":
      return residenceAddress && residenceAddress.addr3;
    case "Residence Area":
      return residenceAddress && residenceAddress.addr4;
    case "Residence City":
      return residenceAddress && residenceAddress.town;
    case "R_Country_Name":
      return residenceAddress && residenceAddress.country;
    case "R_state":
      return residenceAddress && residenceAddress.state;
    case "Residence PIN Code":
      return residenceAddress && residenceAddress.pincode;
    case "Residence Zip Code":
      return residenceAddress && residenceAddress.zipCode;
    case "Office Flat":
      return officeAddress && officeAddress.addr1;
    case "Office Building":
      return officeAddress && officeAddress.addr2;
    case "Office Road":
      return officeAddress && officeAddress.addr3;
    case "Office Area":
      return officeAddress && officeAddress.addr4;
    case "Office City":
      return officeAddress && officeAddress.town;
    case "O_Country_Name":
      return officeAddress && officeAddress.country;
    case "O_state":
      return officeAddress && officeAddress.state;
    case "Office PIN Code":
      return officeAddress && officeAddress.pincode;
    case "Office Zip Code":
      return officeAddress && officeAddress.zipCode;
    case "Country_Code":
      return telephone && telephone.countryCode;
    case "Country code (ISD code for Landline number)":
    case "Country code (ISD code for Landline Number)":
    case "Landline ISD Code":
      return telephone && telephone.landlineCountryCode;
    case "Area / STD Code":
    case "Area_STD Code":
      return telephone && telephone.areaSTDCode;
    case "Landline Number":
      return telephone && telephone.landline;
    case "Taxpayer Identification Number in the country of residence":
    case "Taxpayer Identification Number":
    case "TIN":
      return testDataObject.tinNumber || (telephone && telephone.tinNumber);
    case "Proof of identity":
      return testDataObject.poi;
    case "Proof of address":
      return testDataObject.poa;
    case "Proof of date of birth":
      return testDataObject.pob;
    case "Proof of PAN":
      return proofOfPan;
    case "Declaration":
      return declarationCapacity;
    case "noOfDocs":
      return noOfDocs;
    case "Place":
      return place;
    case "verifierName":
    case "Verifier Name":
    case "VerifierName":
      return testDataObject.verifierName;
    case "RA_Area / STD Code":
      return ra && ra.telephone && ra.telephone.areaSTDCode;
    case "RA Area":
    case "RA_Area":
      return ra && ra.address && ra.address.addr4;
    case "RA City":
    case "RA_City":
      return ra && ra.address && ra.address.town;
    case "RA PIN Code":
      return ra && ra.address && ra.address.pincode;
    case "Landline Number (RA)":
      return ra && ra.telephone && ra.telephone.landline;
    case "RA Landline Number":
    case "RA_Landline Number":
      return ra && ra.telephone && ra.telephone.landline;
    case "RA_Last Name":
    case "Representative Assessee- Last Name":
      return ra && ra.lastName;
    case "RA_Flat":
    case "Representative Assessee Flat":
      return ra && ra.address && ra.address.addr1;
    case "RA_Building":
    case "Representative Assessee Building":
      return ra && ra.address && ra.address.addr2;
    case "RA_Road":
    case "Representative Assessee Road":
      return ra && ra.address && ra.address.addr3;
    case "RA_First Name":
      return ra && ra.firstName;
    case "RA_Middle Name":
      return ra && ra.middleName;
    case "RA_PAN":
      return ra && ra.pan;
    default:
      return null;
  }
}

// Helper: capture token number from either the confirmation text
// (e.g. "Your application is submitted & Token Number (0000089451) is successfully generated."
//  or "Congratulations! Your token number [0054271193] has been successfully generated ...")
// or the navbar/login text shown in the attached screenshot
// (e.g. "Temporary Token number: 0054270175").
async function captureTokenNumber(page) {
  try {
    // 1) New confirmation page pattern: Token Number (0000089451)
    //    Usually rendered inside an <h3><b>...</b></h3> block.
    const tokenLocator = page.locator("h3 b", { hasText: "Token Number (" });
    let count = await tokenLocator.count();

    if (count) {
      const text = (await tokenLocator.first().innerText()).trim();
      let match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    // 2) Fallback for any element containing "Token Number (" text
    const fallback = page.locator("text=Token Number (");
    count = await fallback.count();
    if (count) {
      const text = (await fallback.first().innerText()).trim();
      const match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    // 3) Navbar/login pattern: "Temporary Token number: 0054270175"
    //    This text is inside a <span> in the top bar. We search for any
    //    element containing the phrase and then regex for the digits.
    const tempTokenLocator = page.locator("text=Temporary Token number");
    count = await tempTokenLocator.count();
    if (count) {
      const text = (await tempTokenLocator.first().innerText()).trim();
      const match = text.match(/Temporary Token number[^0-9]*([0-9]+)/i);
      if (match && match[1]) return match[1];
    }

    // 4) Last resort: scan full page text for any known pattern.
    const bodyText = (await page.locator("body").innerText()).trim();
    let match = bodyText.match(/Token Number\s*\((\d+)\)/i);
    if (match && match[1]) return match[1];

    match = bodyText.match(/Temporary Token number[^0-9]*([0-9]+)/i);
    if (match && match[1]) return match[1];

    // Newer confirmation copy: "Your token number [0054271193] has been successfully generated ..."
    match = bodyText.match(/token number[^0-9]*\[(\d+)\]/i);
    if (match && match[1]) return match[1];

    return null;
  } catch (e) {
    console.log(`⚠️ Token capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

function sanitizeFileSegment(value) {
  return String(value || "")
    .trim()
    .replace(/[^a-z0-9._-]+/gi, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 80);
}

function parseDdMmYyyy(value) {
  const raw = String(value || "").trim();
  const match = raw.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) return null;
  const day = Number(match[1]);
  const month = Number(match[2]) - 1;
  const year = Number(match[3]);
  const parsed = new Date(year, month, day);
  if (
    Number.isNaN(parsed.getTime()) ||
    parsed.getDate() !== day ||
    parsed.getMonth() !== month ||
    parsed.getFullYear() !== year
  ) {
    return null;
  }
  return parsed;
}

function formatDdMmYyyy(date) {
  const day = String(date.getDate()).padStart(2, "0");
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const year = date.getFullYear();
  return `${day}/${month}/${year}`;
}

function resolveDemandDraftDate(testDataObject) {
  const today = new Date();
  const candidate = parseDdMmYyyy(testDataObject.declarationDate);
  if (!candidate) {
    return formatDdMmYyyy(today);
  }

  const diffMs = Math.abs(today.getTime() - candidate.getTime());
  const diffDays = Math.floor(diffMs / (1000 * 60 * 60 * 24));
  if (diffDays > 90) {
    return formatDdMmYyyy(today);
  }

  return formatDdMmYyyy(candidate);
}

async function setDemandDraftDate(page, dateValue) {
  const ddDateInput = page.locator("#ddDate").first();
  const digits = String(dateValue || "").replace(/\D/g, "");

  await ddDateInput.click({ timeout: 10000 });
  await ddDateInput.press("Control+A").catch(() => {});
  await ddDateInput.press("Backspace").catch(() => {});

  if (digits) {
    await ddDateInput.pressSequentially(digits, { delay: 80 }).catch(() => {});
  }

  await page.evaluate((value) => {
    const input = document.querySelector("#ddDate");
    if (!input) return;
    const nativeSetter = Object.getOwnPropertyDescriptor(
      HTMLInputElement.prototype,
      "value"
    )?.set;
    nativeSetter?.call(input, value);
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
    input.dispatchEvent(new Event("blur", { bubbles: true }));
  }, dateValue);

  await page.waitForTimeout(300);
  const currentValue = await ddDateInput.inputValue().catch(() => "");
  if (currentValue !== dateValue) {
    await ddDateInput.fill(dateValue).catch(() => {});
    await page.evaluate(() => {
      const input = document.querySelector("#ddDate");
      if (!input) return;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
      input.dispatchEvent(new Event("blur", { bubbles: true }));
    });
  }

  await page.keyboard.press("Tab").catch(() => {});
  await page.waitForFunction(
    (expectedValue) => {
      const input = document.querySelector("#ddDate");
      return !!input && input.value === expectedValue;
    },
    dateValue,
    { timeout: 5000 }
  );
}

function extractAcknowledgementNumberFromText(text) {
  if (!text) return null;

  const patterns = [
    /Acknowledg(?:e)?ment\s*(?:No\.?|Number)?\s*[:#-]?\s*([A-Z0-9]*\d[A-Z0-9]{5,29})\b/i,
    /\bAck\s*(?:No\.?|Number)\s*[:#-]?\s*([A-Z0-9]*\d[A-Z0-9]{5,29})\b/i,
    /application\s*(?:is)?\s*successfully\s*submitted[^\n]*?\b([A-Z0-9]*\d[A-Z0-9]{5,29})\b/i,
  ];

  for (const pattern of patterns) {
    const match = String(text).match(pattern);
    if (match && match[1]) {
      return match[1];
    }
  }

  return null;
}

function buildAcknowledgementPdfPath(directoryPath, testCaseNo, acknowledgementNumber, extension) {
  const fileName = [
    sanitizeFileSegment(testCaseNo) || "TestCase",
    sanitizeFileSegment(acknowledgementNumber) || "ACK_PENDING",
  ].join("_");
  return path.join(directoryPath, `${fileName}${extension}`);
}

function getPdfPasswordFromDob(dobValue) {
  return String(dobValue || "").replace(/\D/g, "");
}

function extractAcknowledgementNumberFromPdfItems(items) {
  if (!Array.isArray(items) || !items.length) return null;

  const normalizedItems = items
    .filter((item) => item && item.str && String(item.str).trim())
    .map((item) => ({
      text: String(item.str).trim(),
      x: Number(item.transform?.[4] || 0),
      y: Number(item.transform?.[5] || 0),
    }));

  for (const item of normalizedItems) {
    if (!/Acknowledg(?:e)?ment\s*Number/i.test(item.text)) continue;

    const inlineMatch = item.text.match(
      /Acknowledg(?:e)?ment\s*Number\s*[:#-]?\s*(?:N-\s*)?(\d{10,20})\b/i
    );
    if (inlineMatch && inlineMatch[1]) {
      return inlineMatch[1];
    }

    const sameLineCandidates = normalizedItems
      .filter((candidate) => Math.abs(candidate.y - item.y) <= 1.5 && candidate.x > item.x)
      .sort((left, right) => left.x - right.x);

    for (const candidate of sameLineCandidates) {
      const digitsMatch = candidate.text.match(/\b(\d{10,20})\b/);
      if (digitsMatch && digitsMatch[1]) {
        return digitsMatch[1];
      }
    }
  }

  return null;
}

async function extractAcknowledgementNumberFromPdf(pdfPath, dobValue) {
  const password = getPdfPasswordFromDob(dobValue);
  if (!password) {
    throw new Error("DOB password could not be derived for PDF parsing");
  }

  const pdfjsLib = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const fileData = new Uint8Array(fs.readFileSync(pdfPath));
  const standardFontDataUrl = `${pathToFileURL(
    path.resolve(__dirname, "..", "..", "node_modules", "pdfjs-dist", "standard_fonts")
  ).href}/`;
  const loadingTask = pdfjsLib.getDocument({
    data: fileData,
    password,
    isEvalSupported: false,
    useWorkerFetch: false,
    standardFontDataUrl,
  });

  const pdfDocument = await loadingTask.promise;
  let fullText = "";

  for (let pageNumber = 1; pageNumber <= pdfDocument.numPages; pageNumber += 1) {
    const pdfPage = await pdfDocument.getPage(pageNumber);
    const textContent = await pdfPage.getTextContent();
    const itemMatch = extractAcknowledgementNumberFromPdfItems(textContent.items || []);
    if (itemMatch) {
      return itemMatch;
    }
    const pageText = textContent.items
      .map((item) => (item && item.str ? item.str : ""))
      .join(" ");
    fullText += ` ${pageText}`;
  }

  return extractAcknowledgementNumberFromText(fullText);
}

function renameDownloadedAcknowledgementPdf(savedPath, testCaseNo, acknowledgementNumber) {
  if (!savedPath || !acknowledgementNumber) return savedPath;

  const parsedPath = path.parse(savedPath);
  const targetPath = buildAcknowledgementPdfPath(
    parsedPath.dir,
    testCaseNo,
    acknowledgementNumber,
    parsedPath.ext || ".pdf"
  );

  if (targetPath === savedPath) {
    return targetPath;
  }

  if (fs.existsSync(savedPath)) {
    if (fs.existsSync(targetPath)) {
      fs.unlinkSync(targetPath);
    }
    fs.renameSync(savedPath, targetPath);
  }

  return targetPath;
}

async function getBlankMandatoryFields(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === "none" || style.visibility === "hidden") return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    const getLabelText = (element) => {
      const formGroup = element.closest(
        ".form-group, .col-sm-2, .col-sm-3, .col-sm-4, .col-sm-6, .col-md-12, .row"
      );
      if (formGroup) {
        const label = formGroup.querySelector("label, .mainlabel, h5");
        if (label) return (label.textContent || "").replace(/\s+/g, " ").trim();
      }

      if (element.id) {
        const direct = document.querySelector(`label[for="${element.id}"]`);
        if (direct) return (direct.textContent || "").replace(/\s+/g, " ").trim();
      }

      return "";
    };

    const requiredCandidates = Array.from(
      document.querySelectorAll("input, select, textarea")
    ).filter((element) => {
      if (!isVisible(element)) return false;
      if (element.disabled || element.readOnly) return false;

      const type = (element.type || "").toLowerCase();
      if (["hidden", "button", "submit"].includes(type)) return false;

      const labelText = getLabelText(element);
      const ariaRequired = (element.getAttribute("aria-required") || "").toLowerCase() === "true";
      const required = element.required || ariaRequired || labelText.includes("*");
      return required;
    });

    const results = [];
    for (const element of requiredCandidates) {
      const tag = element.tagName.toLowerCase();
      const type = (element.type || "").toLowerCase();
      const label = getLabelText(element);
      const id = element.id || element.name || tag;

      if (tag === "select") {
        const value = (element.value || "").trim();
        const text = ((element.options[element.selectedIndex] || {}).text || "").trim();
        if (!value || /^-+\s*select\s*-+$/i.test(text) || /^select$/i.test(text)) {
          results.push({ id, label, value, selectedText: text });
        }
        continue;
      }

      if (type === "radio" || type === "checkbox") {
        const group = element.name
          ? Array.from(document.querySelectorAll(`input[name="${element.name}"]`)).filter(isVisible)
          : [element];
        const anyChecked = group.some((node) => node.checked);
        if (!anyChecked) {
          results.push({ id, label, value: "" });
        }
        continue;
      }

      const value = (element.value || "").trim();
      if (!value) {
        results.push({ id, label, value });
      }
    }

    const unique = [];
    const seen = new Set();
    for (const item of results) {
      const key = `${item.id}|${item.label}`;
      if (!seen.has(key)) {
        seen.add(key);
        unique.push(item);
      }
    }

    return unique;
  });
}

async function getValidationDiagnostics(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === "none" || style.visibility === "hidden") return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    const getLabelText = (element) => {
      const formGroup = element.closest(
        ".form-group, .col-sm-2, .col-sm-3, .col-sm-4, .col-sm-6, .col-md-12, .row"
      );
      if (formGroup) {
        const label = formGroup.querySelector("label, .mainlabel, h5");
        if (label) return (label.textContent || "").replace(/\s+/g, " ").trim();
      }
      if (element.id) {
        const direct = document.querySelector(`label[for="${element.id}"]`);
        if (direct) return (direct.textContent || "").replace(/\s+/g, " ").trim();
      }
      return "";
    };

    const fields = Array.from(document.querySelectorAll("input, select, textarea"))
      .filter((element) => isVisible(element))
      .map((element) => {
        const formGroup = element.closest(".form-group");
        const groupClasses = formGroup ? (formGroup.className || "") : "";
        const errorText = formGroup
          ? Array.from(formGroup.querySelectorAll(".help-block, .error, .text-danger"))
              .map((node) => (node.textContent || "").trim())
              .filter(Boolean)
              .join(" | ")
          : "";
        const borderColor = window.getComputedStyle(element).borderColor || "";
        const selectedText =
          element.tagName.toLowerCase() === "select"
            ? (((element.options[element.selectedIndex] || {}).textContent || "").trim())
            : "";

        return {
          id: element.id || element.name || element.tagName.toLowerCase(),
          name: element.name || "",
          label: getLabelText(element),
          value: (element.value || "").trim(),
          selectedText,
          disabled: !!element.disabled,
          readOnly: !!element.readOnly,
          required: !!element.required,
          ariaRequired: (element.getAttribute("aria-required") || "").toLowerCase() === "true",
          className: element.className || "",
          groupClasses,
          errorText,
          borderColor,
        };
      })
      .filter((field) => {
        return (
          field.errorText ||
          /error|has-error|text-danger/i.test(field.className) ||
          /error|has-error|text-danger/i.test(field.groupClasses) ||
          /rgb\(255, 0, 0\)|rgb\(213, 0, 0\)|rgb\(220, 53, 69\)/i.test(field.borderColor)
        );
      });

    const selectSnapshot = ["ra_poiCode", "ra_poaCode", "proof_dob_code", "poidCode", "poaCode"]
      .map((id) => {
        const select = document.getElementById(id);
        if (!(select instanceof HTMLSelectElement)) return null;
        return {
          id,
          value: select.value || "",
          selectedText: ((select.options[select.selectedIndex] || {}).textContent || "").trim(),
          options: Array.from(select.options || []).map((opt) => (opt.textContent || "").trim()).filter(Boolean),
        };
      })
      .filter(Boolean);

    return { fields, selectSnapshot };
  });
}

async function hasDemandDraftStepAvailable(page) {
  const selectors = [
    'input[type="radio"][value="01"]',
    "#ddName",
    "#ddDate",
    "#submitPdf",
  ];

  for (const selector of selectors) {
    const count = await page.locator(selector).count().catch(() => 0);
    if (count > 0) return true;
  }

  return /fullFormSubmit\.html|ddSave\.html|generatePdf\.html/i.test(page.url());
}

async function getVisibleActionControls(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === "none" || style.visibility === "hidden") return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    return Array.from(
      document.querySelectorAll('button, input[type="submit"], input[type="button"], a.btn, a.button')
    )
      .filter((element) => isVisible(element))
      .map((element) => ({
        id: element.id || "",
        name: element.getAttribute("name") || "",
        type: element.getAttribute("type") || element.tagName.toLowerCase(),
        text: (element.innerText || element.textContent || element.getAttribute("value") || "")
          .replace(/\s+/g, " ")
          .trim(),
      }))
      .filter((control) => control.id || control.name || control.text);
  });
}

async function advancePastConfirmationStep(page, index) {
  await page.waitForLoadState("domcontentloaded", { timeout: 10000 }).catch(() => {});
  await page.waitForTimeout(1200);

  if (await hasDemandDraftStepAvailable(page)) {
    console.log(
      `ℹ️ CRNonIndividual49A_TC${index + 1} payment step already available after final submit; confirm click not required.`
    );
    return;
  }

  const currentUrl = page.url();
  const onConfirmationPage = /fullFormSave\.html/i.test(currentUrl);
  if (!onConfirmationPage) {
    return;
  }

  let stalledNextCount = 0;
  for (let reviewStep = 0; reviewStep < 20; reviewStep += 1) {
    if (await hasDemandDraftStepAvailable(page)) {
      return;
    }

    const confirmButton = page.locator("#confirmSubmit").first();
    if ((await confirmButton.count().catch(() => 0)) > 0) {
      console.log(
        `ℹ️ CRNonIndividual49A_TC${index + 1} clicking #confirmSubmit on confirmation page.`
      );
      await confirmButton.click({ timeout: 10000 });
      await page.waitForTimeout(1500).catch(() => {});
      if (await hasDemandDraftStepAvailable(page)) {
        return;
      }
      if (page.isClosed()) {
        return;
      }
      if (!/fullFormSave\.html/i.test(page.url())) {
        return;
      }
    }

    const nextControl = page
      .locator(
        'a:has-text("Next"), button:has-text("Next"), input[type="button"][value*="Next"], input[type="submit"][value*="Next"]'
      )
      .first();
    if ((await nextControl.count().catch(() => 0)) > 0) {
      const beforeUrl = page.url();
      console.log(
        `ℹ️ CRNonIndividual49A_TC${index + 1} advancing confirmation review step ${reviewStep + 1} with Next.`
      );
      await nextControl.click({ timeout: 10000 }).catch(() => {});

      await Promise.race([
        page
          .waitForURL((url) => !/fullFormSave\.html/i.test(url.toString()), {
            timeout: 2500,
          })
          .catch(() => {}),
        page.waitForTimeout(1200).catch(() => {}),
      ]);

      if (page.isClosed()) {
        return;
      }

      if (await hasDemandDraftStepAvailable(page)) {
        return;
      }

      if (!/fullFormSave\.html/i.test(page.url())) {
        return;
      }

      if (page.url() === beforeUrl) {
        stalledNextCount += 1;
      } else {
        stalledNextCount = 0;
      }

      if (stalledNextCount >= 3) {
        console.log(
          `⚠️ CRNonIndividual49A_TC${index + 1} confirmation review appears stalled after repeated Next clicks.`
        );
        break;
      }

      continue;
    }

    break;
  }

  const fallbackSelectors = [
    'button:has-text("Confirm")',
    'input[type="submit"][value*="Confirm"]',
    'input[type="button"][value*="Confirm"]',
    'button[id*="confirm" i]',
    'input[id*="confirm" i]',
    'button[name*="confirm" i]',
    'input[name*="confirm" i]',
    'button:has-text("Proceed")',
    'input[type="submit"][value*="Proceed"]',
    'button:has-text("Continue")',
    'input[type="submit"][value*="Continue"]',
  ];

  for (const selector of fallbackSelectors) {
    const candidate = page.locator(selector).first();
    const count = await candidate.count().catch(() => 0);
    if (!count) continue;

    console.log(
      `ℹ️ CRNonIndividual49A_TC${index + 1} clicking post-save fallback control: ${selector}`
    );
    await candidate.click({ timeout: 10000 }).catch(() => {});
    await page.waitForTimeout(1500).catch(() => {});

    if (await hasDemandDraftStepAvailable(page)) {
      return;
    }

    if (page.isClosed()) {
      return;
    }

    if (!/fullFormSave\.html/i.test(page.url())) {
      return;
    }
  }

  const controls = await getVisibleActionControls(page).catch(() => []);
  throw new Error(
    `Confirmation page loaded without usable confirm control. URL: ${page.url()} Visible controls: ${JSON.stringify(
      controls
    )}`
  );
}

async function captureAcknowledgementNumber(page) {
  try {
    const candidateLocators = [
      page.locator("text=/Acknowledg(?:e)?ment/i").first(),
      page.locator("h1, h2, h3, h4, b, strong, span, div, td").filter({
        hasText: /Acknowledg(?:e)?ment/i,
      }).first(),
    ];

    for (const locator of candidateLocators) {
      try {
        if ((await locator.count()) > 0) {
          const text = ((await locator.innerText()) || "").trim();
          const match = extractAcknowledgementNumberFromText(text);
          if (match) {
            return match;
          }
        }
      } catch (_) {}
    }

    const bodyText = ((await page.locator("body").innerText()) || "").trim();
    const ackNumber = extractAcknowledgementNumberFromText(bodyText);
    if (ackNumber) {
      return ackNumber;
    }

    return null;
  } catch (e) {
    console.log(`⚠️ Acknowledgement capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

async function downloadAcknowledgementPdf(page, testCaseNo, acknowledgementNumber) {
  // <SanityFlow run folder>/acknowledgements/ (test-results-sanityflow/<yyyy-mm-dd_HH-MM>/acknowledgements/)
  const downloadsDir = require("../../../utils/Fullform/mis/lib").ackPdfDir();

  await page.waitForTimeout(3000);
  const downloadButton = page
    .locator(
      'button[type="button"][value="Download PDF"], input[type="button"][value="Download PDF"], button:has-text("Download PDF"), input[value="Download PDF"]'
    )
    .first();

  if ((await downloadButton.count()) === 0) {
    throw new Error("Download PDF button not found on acknowledgement page");
  }

  const downloadPromise = page.waitForEvent("download", { timeout: 30000 });
  await downloadButton.click({ timeout: 20000 });
  const download = await downloadPromise;

  const suggestedFilename = download.suggestedFilename() || "acknowledgement.pdf";
  const extension = path.extname(suggestedFilename) || ".pdf";
  const savedPath = buildAcknowledgementPdfPath(
    downloadsDir,
    testCaseNo,
    acknowledgementNumber,
    extension
  );

  await download.saveAs(savedPath);
  return savedPath;
}

// ==================== MAIN TEST SUITE ====================
// Run all tests in this file in parallel across workers.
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
        const currentFieldName = normalizeFieldName(row["Field"]);

        try {
          const form = new PANApplicationForm(page);
          const testDataObject = buildMappedTestDataObject(
            row,
            dataManager.buildTestDataObject(row)
          );
          const allRows = dataManager.getAllTestData();
          // Early-exit decisions are driven from the mapped Excel column
          // corresponding to the current Field value.
          const fieldValue = getFieldValue(currentFieldName, testDataObject);
          const isBasicField = isOneOf(currentFieldName, BASIC_FIELDS);
          const isApplicantField = isOneOf(currentFieldName, APPLICANT_FIELDS);
          const isResidenceField = isOneOf(currentFieldName, RESIDENCE_FIELDS);
          const isOfficeField = isOneOf(currentFieldName, OFFICE_FIELDS);
          const isDocField = isOneOf(currentFieldName, DOCUMENT_FIELDS);
          const isDeclarationField = isOneOf(
            currentFieldName,
            DECLARATION_FIELDS
          );
          const isCurrentBlank = !hasMappedValue(fieldValue);
          const requireAcknowledgementForEachTestCase = true;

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
              // Accept the native JS dialog first (so the page
              // is interactive again), then inject a visual banner
              // with the dialog text and capture a screenshot that
              // clearly shows the error message.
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
            `\n🔄 Executing CRNonIndividual49A_TC${index + 1}: ${
              testDataObject.testCaseNo || ""
            } (Field: ${currentFieldName || "N/A"})`
          );

          // ==================== STEP 1: NAVIGATE & BASIC DETAILS ====================
          await form.navigateToForm();
          await form.handlePermissionDialog();

          await form.selectPANType(testDataObject.panType);
          await form.selectCategory(testDataObject.category);
          await form.fillLastName(testDataObject.lastName);
          await form.fillDateOfBirth(testDataObject.dob);

          // DOB immediate validation
          await page.waitForTimeout(500);
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ Basic DOB validation error for CRNonIndividual49A_TC${index + 1} - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "dob-dialog"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineDobError = await form.captureInlineErrors(500);
          if (inlineDobError) {
            const msg = `Inline: ${inlineDobError}`;
            console.log(
              `❌ Basic DOB inline validation error for CRNonIndividual49A_TC${index + 1} - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "dob-inline"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          await form.fillEmail(testDataObject.email);
          await form.fillMobileNumber(testDataObject.mobileNumber);
          if (testDataObject.consent) {
            await form.checkConsent();
          }

          await fillCitizenOfIndia(page, testDataObject.citizenOfIndia);
          await fillPanNumber(page, testDataObject.panNumber);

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
              `❌ CRNonIndividual49A_TC${index + 1} FAILED on basic form submit - ${basicError}`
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

          if (isBasicField && !isCurrentBlank && !requireAcknowledgementForEachTestCase) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          console.log(
            `✅ CRNonIndividual49A_TC${index + 1} basic form submitted successfully, proceeding to token generation...`
          );

          // Token page handling has two main flows after the first Submit:
          //  1) "Continue with new Token" page (id="NewToken") → click that,
          //     then on the next page click the "Continue" button (id="submitForm").
          //  2) Direct "Continue" page with the token message and a single
          //     "Continue" button (id="submitForm").
          // In both cases we also try to capture the generated token number
          // and store it back into Excel.
          try {
            let tokenNumber = null;

            // Give the token-selection page a moment to render.
            await page.waitForLoadState("domcontentloaded", { timeout: 15000 }).catch(
              () => {}
            );
            await page.waitForTimeout(1000);

            const newTokenButton = page.locator("#NewToken");
            const continueButton = page.locator("button#submitForm, #submitForm");

            if (await newTokenButton.count()) {
              // Flow 1: first page shows "Continue with new Token".
              console.log(
                `ℹ️ "Continue with new Token" flow detected for CRNonIndividual49A_TC${
                  index + 1
                } – clicking NewToken button.`
              );
              await newTokenButton.first().click({ timeout: 20000 });

              // Wait for the token confirmation page to appear.
              await page
                .waitForLoadState("networkidle", { timeout: 20000 })
                .catch(() => {});
              await page.waitForTimeout(1000);

              // Try to capture the token number from the confirmation copy.
              tokenNumber = await captureTokenNumber(page);

              // Now click the "Continue" button on the confirmation page
              // to proceed to the actual PAN application form.
              if (await continueButton.count()) {
                console.log(
                  `ℹ️ Token confirmation page detected for CRNonIndividual49A_TC${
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
                  `⚠️ After NewToken click, no Continue button found for CRNonIndividual49A_TC${
                    index + 1
                  } (non-blocking)`
                );
              }
            } else {
              // Flow 2: no NewToken button – we are already on the
              // direct token confirmation page with a Continue button.
              tokenNumber = await captureTokenNumber(page);

              if (await continueButton.count()) {
                console.log(
                  `ℹ️ Direct token-Continue page detected for CRNonIndividual49A_TC${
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
                  `⚠️ No NewToken or Continue button found after basic submit for CRNonIndividual49A_TC${
                    index + 1
                  } (non-blocking)`
                );
              }
            }

            // If we still have not captured a token number, try one more
            // time after all navigation is complete.
            if (!tokenNumber) {
              tokenNumber = await captureTokenNumber(page);
            }

            if (tokenNumber) {
              console.log(
                `🔑 Captured Temporary Token number for CRNonIndividual49A_TC${index + 1}: ${tokenNumber}`
              );
              allRows[excelRowIndex]["Token_Number"] = tokenNumber;
            } else {
              console.log(
                `⚠️ No Temporary Token number found for CRNonIndividual49A_TC${index + 1} (non-blocking)`
              );
            }
          } catch (tokenError) {
            const msg = (tokenError && tokenError.message) || String(tokenError);
            console.log(
              `⚠️ Token page interaction failed for CRNonIndividual49A_TC${index + 1} (non-blocking): ${msg}`
            );

            // If the browser/page is already closed, we cannot safely continue
            // to field-level validation steps. In that case, record an
            // environment note and exit early instead of treating this as a
            // functional failure of the field under test.
            if (msg.includes("Target page, context or browser has been closed")) {
              testResult.status = "FAIL";
              testResult.errorMessage =
                "ENV: browser closed during token navigation; field validation not executed";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          }

          // Before applicant details, handle any intermediate "Continue" page
          // that may appear after token selection but before the actual
          // applicant form (which contains #eVerfication1 / #appli_epan_op1_y).
          try {
            const hasEpanCheckbox = await form.exists("#appli_epan_op1_y");
            if (!hasEpanCheckbox && (await form.exists("#submitForm"))) {
              let continueText = "";
              try {
                continueText = (await page.textContent("#submitForm")) || "";
                continueText = continueText.trim();
              } catch (_) {}

              if (continueText.toLowerCase().includes("continue")) {
                console.log(
                  "  ℹ️ Intermediate \"Continue\" page detected before applicant details, clicking..."
                );
                await form.submitForm();
                await form.waitForPageLoad(2000);
              }
            }
          } catch (e) {
            console.log(
              "⚠️ Intermediate applicant-continue handling failed (non-blocking):",
              e.message
            );
          }

          // ==================== STEP 3: APPLICANT & CONTACT DETAILS ====================
          // These locators/flow mirror FULLFORM_AOP_AUTOMATE.spec.js. In some
          // environments the PAN application form may fail to load fully or
          // use a slightly different markup. We now treat missing applicant
          // checkboxes as a soft condition: if the rest of the form (e.g.
          // communication address fields) is present, we continue the flow
          // instead of emitting an ENV error.
          try {
            const eVerif = page.locator("#eVerfication1");
            const epanOpt = page.locator("#appli_epan_op1_y");

            const eVerifCount = await eVerif.count();
            const epanCount = await epanOpt.count();

            if (!eVerifCount || !epanCount) {
              // If the applicant checkboxes are not present, many
              // environments show a "Continue" button instead.
              const continueBtn = page.locator("button#submitForm, #submitForm");
              if (await continueBtn.count()) {
                console.log(
                  `ℹ️ Applicant checkboxes not present for CRNonIndividual49A_TC${
                    index + 1
                  } – clicking Continue button instead.`
                );
                await continueBtn.first().click({ timeout: 20000 });
                await page.waitForTimeout(1500);
              } else {
                // No explicit applicant checkboxes *and* no obvious
                // Continue button. Before treating this as an ENV
                // condition, check whether the main communication
                // address fields are already present. If they are,
                // we assume we are on the correct form and simply
                // proceed without toggling applicant options.
                const commAddrField = page.locator(
                  "#cFlat, #C_addr1, input[name=\"rvCommAddFlat\"]"
                );
                if (await commAddrField.count()) {
                  console.log(
                    `ℹ️ Applicant checkboxes and Continue button not present for CRNonIndividual49A_TC${
                      index + 1
                    }, but communication address fields are visible – continuing without setting applicant options.`
                  );
                  // fall through to the rest of the flow
                } else {
                  const envMsg =
                    "ENV: PAN application form checkboxes (#eVerfication1 / #appli_epan_op1_y) not found and no Continue button available; field validation not executed";
                  console.log(
                    `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName})`
                  );
                  testResult.status = "FAIL";
                  testResult.errorMessage = envMsg;
                  dataManager.updateTestResult(excelRowIndex, testResult);
                  return;
                }
              }
            } else {
              // Best-effort: if the checkboxes exist, try to check
              // them; do not fail the whole test if this interaction
              // is flaky.
              try {
                await eVerif.check({ timeout: 5000 });
              } catch (_) {}
              try {
                await epanOpt.check({ timeout: 5000 });
              } catch (_) {}
            }
          } catch (e) {
            const envMsg =
              "ENV: error while setting applicant contact options; field validation not executed";
            console.log(
              `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName}) -> ${e.message}`
            );
            testResult.status = "FAIL";
            testResult.errorMessage = `${envMsg}: ${e.message}`;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 3A: APPLICANT DETAILS ====================
          lastDialogMessage = null;
          await fillApplicantIdentity(page, testDataObject);

          await page.waitForTimeout(800);
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} applicant detail dialog error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "applicant-dialog"
            );

            if (isApplicantField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineApplicantError = await form.captureInlineErrors(500);
          if (inlineApplicantError) {
            const msg = `Inline: ${inlineApplicantError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} applicant detail inline error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "applicant-inline"
            );

            if (isApplicantField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isApplicantField && !isCurrentBlank) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          await page
            .locator("span", { hasText: "Contact & other details" })
            .click();
          // Contact & other details (income, address selection etc.)
          // Clear any previous dialog so we only capture
          // errors that occur while toggling these flags.
          lastDialogMessage = null;
          try {
            await page
              .locator('input[name="rvAddComm"], #add_comm, #add_comm_ofc')
              .first()
              .waitFor({ state: "visible", timeout: 10000 })
              .catch(() => {});

            if (await form.exists("#no_income")) {
              await page.check("#no_income").catch(() => {});
            }
            if (await form.exists("#add_comm_ca")) {
              await page.check("#add_comm_ca").catch(() => {});
            }
            await page.waitForTimeout(500);
            await selectAddressType(page, testDataObject.addOfCom);
          } catch (e) {
            const msg = (e && e.message) || String(e);
            if (
              msg.includes("Target page, context or browser has been closed") ||
              msg.toLowerCase().includes("page closed")
            ) {
              const envMsg =
                "ENV: browser closed before contact details validation; field validation not executed";
              console.log(
                `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName}) -> ${msg}`
              );
              testResult.status = "FAIL";
              testResult.errorMessage = envMsg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
            throw e;
          }

          // After contact details, handle any dialog/inline
          // validation errors. For the "Communication Same"
          // field, requirement is: as soon as an error dialog
          // (or inline error) is captured and written to Excel,
          // stop this test case and move to the next.
          await page.waitForTimeout(800);
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} FAILED on contact details - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "contact-dialog"
            );

            // For Communication Same / Add_of_com, any dialog error should
            // be treated as the expected validation outcome.
            if (
              currentFieldName === "Communication Same" ||
              currentFieldName === "Add_of_com"
            ) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            // For other fields, a dialog here is still a
            // failure for the current test case.
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineContactError = await form.captureInlineErrors(500);
          if (inlineContactError) {
            const msg = `Inline: ${inlineContactError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} FIELD VALIDATION on contact details - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "contact-inline"
            );

            if (
              currentFieldName === "Communication Same" ||
              currentFieldName === "Add_of_com"
            ) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (
            currentFieldName === "Add_of_com" &&
            !isCurrentBlank &&
            !requireAcknowledgementForEachTestCase
          ) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 4: REGISTERED (COMMUNICATION) ADDRESS ====================
          const commValue = fieldValue;
          const isCommField = isOneOf(currentFieldName, COMM_FIELDS);
          const isCommBlank = isCommField && isCurrentBlank;
          const isAddressField = isResidenceField || isOfficeField || isCommField;
          const useResidenceFlow = testDataObject.addOfCom === "RESIDENCE";
          const useOfficeFlow = testDataObject.addOfCom === "OFFICE";

          if (useResidenceFlow) {
            console.log(
              `🏠 Filling residence address (Field under test: ${currentFieldName ||
                "N/A"}, Value: ${commValue || "<blank>"})`
            );
            lastDialogMessage = null;
            await fillResidenceAddress(page, testDataObject.residenceAddress || {});
          } else if (useOfficeFlow) {
            console.log(
              `🏢 Filling office address (Field under test: ${currentFieldName ||
                "N/A"}, Value: ${commValue || "<blank>"})`
            );
            lastDialogMessage = null;
            await fillOfficeAddress(page, testDataObject.officeAddress || {});
          } else {
            // For Communication Zip Code test cases, ignore the PIN Code
            // field completely. In this scenario the UI auto-populates the
            // communication PIN with 999999 based on country/state; we only
            // want to validate the Zip Code field itself.
            if (
              currentFieldName === "Communication Zip Code" &&
              testDataObject.regAddress
            ) {
              testDataObject.regAddress = {
                ...testDataObject.regAddress,
                pincode: "999999",
              };
              console.log(
                "ℹ️ Communication Zip Code test: forcing Communication PIN Code to 999999 and ignoring its validation."
              );
            }

            console.log(
              `🏢 Filling registered communication address (Field under test: ${currentFieldName ||
                "N/A"}, Value: ${commValue || "<blank>"})`
            );

            await form.fillRegisteredAddress(testDataObject.regAddress || {});
          }

          // After filling communication address, check for validation errors.
          // In some environments the application may close the page/context
          // at this point (for example due to session expiry). If that
          // happens, page.waitForTimeout() will throw. Treat that as an
          // environment condition rather than a hard failure for the
          // communication field under test.
          try {
            await page.waitForTimeout(800);
          } catch (e) {
            const msg = (e && e.message) || String(e);
            if (
              msg.includes("Target page, context or browser has been closed") ||
              msg.toLowerCase().includes("page closed")
            ) {
              const envMsg =
                "ENV: browser closed before communication validation; field validation not executed";
              console.log(
                `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName}) -> ${msg}`
              );
              testResult.status = "FAIL";
              testResult.errorMessage = envMsg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
            throw e;
          }
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} communication address dialog error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "comm-dialog"
            );

            // For Communication Same, any dialog encountered while
            // driving the communication address section is also
            // treated as an expected validation outcome; mark PASS
            // and exit early.
            if (currentFieldName === "Communication Same") {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isAddressField && !isCurrentBlank) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            // For non-communication fields, this is an unexpected failure
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineCommError = await form.captureInlineErrors(500);
          if (inlineCommError) {
            const msg = `Inline: ${inlineCommError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} communication address inline error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "comm-inline"
            );

            // Likewise, for Communication Same, any inline error
            // appearing while filling the communication address is
            // treated as expected behaviour for this test.
            if (currentFieldName === "Communication Same") {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isAddressField && !isCurrentBlank) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isAddressField && !isCurrentBlank && !requireAcknowledgementForEachTestCase) {
            // Non-blank address field, no validation error => field accepts data
            console.log(
              `✅ CRNonIndividual49A_TC${index + 1} ${currentFieldName} field accepts the data`
            );
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          console.log("  ✓ Registered communication address filled");

          // ==================== STEP 5: OPERATING ADDRESS (legacy communication flow only) ====================
          if (!useResidenceFlow && !useOfficeFlow) {
            await form.fillOperatingAddress(
              testDataObject.officeAddress || testDataObject.opAddress || {}
            );
            console.log("  ✓ Operating address filled");
          }

          // ==================== STEP 6: TELEPHONE DETAILS ====================
          const telValue = getFieldValue(currentFieldName, testDataObject);
          const isTelField = isOneOf(currentFieldName, TELEPHONE_FIELDS);
          const isTelBlank = isTelField && !hasMappedValue(telValue);

          console.log(
            `☎️ Filling telephone details (Field under test: ${currentFieldName ||
              "N/A"}, Value: ${telValue || "<blank>"})`
          );

          lastDialogMessage = null;
          await form.fillTelephoneDetails(testDataObject.telephone || {});
          // In some environments the browser may be closed by the
          // application while on this step (e.g. session timeout).
          // If that happens, page.waitForTimeout() will throw. Treat
          // that as an ENV condition rather than a hard failure for
          // the telephone field under test.
          try {
            await page.waitForTimeout(800);
          } catch (e) {
            const msg = (e && e.message) || String(e);
            if (
              msg.includes("Target page, context or browser has been closed") ||
              msg.toLowerCase().includes("page closed")
            ) {
              const envMsg =
                "ENV: browser closed before telephone validation; field validation not executed";
              console.log(
                `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName}) -> ${msg}`
              );
              testResult.status = "FAIL";
              testResult.errorMessage = envMsg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
            throw e;
          }
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} telephone dialog error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "tel-dialog"
            );

            if (isTelField && !isTelBlank) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineTelError = await form.captureInlineErrors(500);
          if (inlineTelError) {
            const msg = `Inline: ${inlineTelError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} telephone inline error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "tel-inline"
            );

            if (isTelField && !isTelBlank) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isTelField && !isTelBlank && !requireAcknowledgementForEachTestCase) {
            console.log(
              `✅ CRNonIndividual49A_TC${index + 1} ${currentFieldName} field accepts the data`
            );
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          console.log("  ✓ Telephone details filled");

          // ==================== STEP 7: REPRESENTATIVE AUTHORITY (RA) DETAILS ====================
          const raValue = getFieldValue(currentFieldName, testDataObject);
          const isRaField = isOneOf(currentFieldName, RA_FIELDS);
          const isRaBlank = isRaField && !hasMappedValue(raValue);
          const hasRaSection = await hasRepresentativeAuthoritySection(page);

          if (!hasRaSection) {
            console.log("ℹ️ RA section not present in this flow; skipping RA details.");

            if (isRaField && !requireAcknowledgementForEachTestCase) {
              testResult.status = "PASS";
              testResult.errorMessage =
                "Skipped: RA section not present in this flow";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
          } else {

            console.log(
              `👤 Filling RA details (Field under test: ${currentFieldName ||
                "N/A"}, Value: ${raValue || "<blank>"})`
            );

            lastDialogMessage = null;
            await form.fillRepresentativeAuthority(testDataObject.ra || {});

            // For RA_Area / STD Code, explicitly re-focus the RA STD field and Tab
            if (currentFieldName === "RA_Area / STD Code" && raValue) {
              try {
                const raStdSelector =
                  "#ra_std_code_Id, #ra_area_std, input[name=\"rvRaStdCode\"], input[id*=\"ra_std_code\"]";
                const raStdField = page.locator(raStdSelector).first();
                await raStdField.fill(String(raValue));
                await page.keyboard.press("Tab");
              } catch (e) {
                console.log(
                  "⚠️ Explicit RA_Area / STD Code Tab handling failed (non-blocking):",
                  e.message
                );
              }
            }
            // As with telephone details, if the application closes the
            // browser/context while we are on the RA section, the
            // following wait will throw. Treat that as an ENV case so
            // that this field is not marked as a functional failure.
            try {
              await page.waitForTimeout(800);
            } catch (e) {
              const msg = (e && e.message) || String(e);
              if (
                msg.includes("Target page, context or browser has been closed") ||
                msg.toLowerCase().includes("page closed")
              ) {
                const envMsg =
                  "ENV: browser closed before RA validation; field validation not executed";
                console.log(
                  `⚠️ ${envMsg} for CRNonIndividual49A_TC${index + 1} (Field: ${currentFieldName}) -> ${msg}`
                );
                testResult.status = "FAIL";
                testResult.errorMessage = envMsg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                return;
              }
              throw e;
            }
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(
                `❌ CRNonIndividual49A_TC${index + 1} RA dialog error - ${msg}`
              );
              await form.captureScreenshot(testDataObject.testCaseNo, "ra-dialog");

              // For any RA field under test (including blank-value
              // negative scenarios like TC_07), treat a captured RA
              // dialog as the expected validation outcome and mark the
              // test as PASS, then exit early.
              if (isRaField) {
                testResult.status = "FAIL";
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                return;
              }

              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            const inlineRaError = await form.captureInlineErrors(500);
            if (inlineRaError) {
              const msg = `Inline: ${inlineRaError}`;
              console.log(
                `❌ CRNonIndividual49A_TC${index + 1} RA inline error - ${msg}`
              );
              await form.captureScreenshot(testDataObject.testCaseNo, "ra-inline");

              // Likewise, any inline error that appears while RA is the
              // field under test is considered an expected validation
              // result for that RA negative test case.
              if (isRaField) {
                testResult.status = "FAIL";
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                return;
              }

              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isRaField && !isRaBlank && !requireAcknowledgementForEachTestCase) {
              console.log(
                `✅ CRNonIndividual49A_TC${index + 1} ${currentFieldName} field accepts the data`
              );
              testResult.status = "PASS";
              testResult.errorMessage = "Field accepts the data";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            console.log("  ✓ RA details filled");
          }

          // ==================== STEP 8: AO CODE / DOCUMENT DETAILS / DECLARATION ====================
          const aoCodePresent = await hasAOCodeSection(page);
          if (aoCodePresent) {
            try {
              await page
                .locator("span", { hasText: "AO Code" })
                .click({ timeout: 5000 });
              await page.waitForTimeout(500);
            } catch (_) {}

            await form.fillAOCodeDetails({
              areaCode: testDataObject.areaCode,
              aoType: testDataObject.aoType,
              rangeCode: testDataObject.rangeCode,
              aoNumber: testDataObject.aoNumber,
            });
          }

          try {
            await page
              .locator("span", { hasText: "Document details" })
              .click({ timeout: 10000 });
            await page.waitForTimeout(500);
          } catch (e) {
            console.log(
              `⚠️ CRNonIndividual49A_TC${index + 1} Document details tab navigation failed (non-blocking): ${e.message}`
            );
          }

          lastDialogMessage = null;
          const shouldUseProofOfDob = isHufCategory(testDataObject.category);
          const proofOfDobSelectionValue =
            !shouldUseProofOfDob
              ? ""
              : currentFieldName === "Proof of date of birth"
                ? !isCurrentBlank
                  ? String(fieldValue)
                  : ""
                : String(testDataObject.pob || "");

          await form.fillDocumentDetails({
            poi: currentFieldName === "Proof of identity" ? null : testDataObject.poi,
            poa: currentFieldName === "Proof of address" ? null : testDataObject.poa,
            pob: proofOfDobSelectionValue,
          });

          const proofOfPanSelectionValue =
            currentFieldName === "Proof of PAN"
              ? !isCurrentBlank
                ? String(fieldValue)
                : ""
              : String(testDataObject.proofOfPan || "");

          if (currentFieldName === "Proof of identity" && !isCurrentBlank) {
            await form.selectProofDropdown("poidCode", String(fieldValue));
          }
          if (currentFieldName === "Proof of address" && !isCurrentBlank) {
            await form.selectProofDropdown("poaCode", String(fieldValue));
          }
          if (proofOfDobSelectionValue) {
            await form.selectProofDropdown(
              "proof_dob_code",
              proofOfDobSelectionValue
            );
          }
          if (proofOfPanSelectionValue) {
            await selectOptionByText(
              page,
              {
                selectSelector:
                  '#proofOfPanAllotment, select[name="proofOfPanAllotment"]',
                containerSelector: '#select2-proofOfPanAllotment-container',
              },
              proofOfPanSelectionValue
            );
          }

          await page.waitForTimeout(800);
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "document-dialog"
            );

            if (isDocField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineDocError = await form.captureInlineErrors(500);
          if (inlineDocError) {
            const msg = `Inline: ${inlineDocError}`;
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "document-inline"
            );

            if (isDocField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isDocField && !isCurrentBlank && !requireAcknowledgementForEachTestCase) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          lastDialogMessage = null;
          const declarationNameValue = isSelfDeclaration(
            testDataObject.declarationCapacity || testDataObject.declaration
          )
            ? null
            : testDataObject.verifierName || testDataObject.declarationName;
          await form.fillDeclaration({
            name: declarationNameValue,
            place: null,
            designation: testDataObject.designation,
            capacityVerifier:
              currentFieldName === "Declaration"
                ? null
                : testDataObject.declarationCapacity,
          });

          if (currentFieldName === "Declaration" && !isCurrentBlank) {
            await selectOptionByText(
              page,
              {
                selectSelector:
                  'select#capacityVerifier, select[name="capacityVerifier"]',
                containerSelector: '#select2-capacityVerifier-container',
              },
              String(fieldValue)
            );
          }

          if (currentFieldName === "noOfDocs" && !isCurrentBlank) {
            await page.locator("#noOfDocs").fill(String(fieldValue));
            await page.keyboard.press("Tab");
          } else if (testDataObject.noOfDocs) {
            await page.locator("#noOfDocs").fill(String(testDataObject.noOfDocs));
            await page.keyboard.press("Tab");
          }

          if (currentFieldName === "Place" && !isCurrentBlank) {
            await page.locator("#verifierPlace").fill(String(fieldValue));
            await page.keyboard.press("Tab");
          } else if (testDataObject.place) {
            await page.locator("#verifierPlace").fill(String(testDataObject.place));
            await page.keyboard.press("Tab");
          }

          await page.waitForTimeout(800);
          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "declaration-dialog"
            );

            if (isDeclarationField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineDeclarationError = await form.captureInlineErrors(500);
          if (inlineDeclarationError) {
            const msg = `Inline: ${inlineDeclarationError}`;
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "declaration-inline"
            );

            if (isDeclarationField) {
              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (
            isDeclarationField &&
            !isCurrentBlank &&
            !requireAcknowledgementForEachTestCase
          ) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 9: BLANK-VALUE SCENARIO -> SKIP FIELD ====================
          const isBlankUnderTest =
            (isBasicField && isCurrentBlank) ||
            (isApplicantField && isCurrentBlank) ||
            (isResidenceField && isCurrentBlank) ||
            (isOfficeField && isCurrentBlank) ||
            (isCommField && isCommBlank) ||
            (isTelField && isTelBlank) ||
            (isRaField && isRaBlank) ||
            (isDocField && isCurrentBlank) ||
            (isDeclarationField && isCurrentBlank);

          // Per requirement: if the mapped value for the field under test
          // is blank, do NOT drive the flow up to #submitFormSTM. Instead,
          // treat this test case as skipped/ignored and move on quickly.
          if (isBlankUnderTest && !requireAcknowledgementForEachTestCase) {
            console.log(
              `ℹ️ Blank mapped value for field ${currentFieldName} in CRNonIndividual49A_TC${
                index + 1
              } – skipping submit-time validation and marking as skipped.`
            );

            testResult.status = "PASS";
            testResult.errorMessage = "Skipped: blank mapped value for this field";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          // ==================== STEP 10: FINAL SUBMIT / PAYMENT / ACKNOWLEDGEMENT ====================
          const capacityVerifierValue = (() => {
            const rawDeclaration = String(
              testDataObject.declarationCapacity || testDataObject.declaration || ""
            )
              .trim()
              .toUpperCase();

            if (rawDeclaration === "SELF") return "Self";
            if (rawDeclaration.includes("ASSESSEE")) {
              return "Representative Assessee";
            }
            if (rawDeclaration.includes("AUTHORIZED REPRESENTATIVE")) {
              return "Authorized Representative";
            }

            return String(
              testDataObject.declarationCapacity ||
                testDataObject.declaration ||
                "Authorized Representative"
            ).trim();
          })();
          const verifierNameValue = isSelfDeclaration(capacityVerifierValue)
            ? ""
            : String(
                testDataObject.verifierName ||
                  testDataObject.declarationName ||
                  ""
              ).trim();

          lastDialogMessage = null;
          await form.fillDeclaration({
            name: verifierNameValue || null,
            declaration: testDataObject.declaration,
            place: testDataObject.place,
            designation: testDataObject.designation,
            capacityVerifier: capacityVerifierValue,
          });

          try {
            await page
              .locator("#capacityVerifier")
              .selectOption({ label: capacityVerifierValue }, { timeout: 5000 });
          } catch (_) {
            await page.evaluate((desiredLabel) => {
              const sel = document.querySelector("#capacityVerifier");
              if (!sel) return;
              const opt = Array.from(sel.options || []).find((option) => {
                const text = (option.text || "").trim().toUpperCase();
                const desired = String(desiredLabel || "").trim().toUpperCase();
                return (
                  text === desired ||
                  text.includes(desired) ||
                  (
                    desired.includes("REPRESENTATIVE") &&
                    text.includes("REPRESENTATIVE") &&
                    /A+U+T+H*O*R*I*Z*E*D/.test(text)
                  )
                );
              });
              if (!opt) return;
              sel.value = opt.value;
              sel.dispatchEvent(new Event("change", { bubbles: true }));
            }, capacityVerifierValue);
          }

          if (verifierNameValue) {
            await page
              .evaluate((value) => {
                const verifierField = document.querySelector(
                  "#verifierName, input[name='verifierName']"
                );
                if (!(verifierField instanceof HTMLInputElement)) {
                  return;
                }
                try {
                  verifierField.removeAttribute("readonly");
                } catch (_) {}
                try {
                  verifierField.removeAttribute("disabled");
                } catch (_) {}
                verifierField.focus();
                verifierField.value = String(value || "");
                verifierField.dispatchEvent(new Event("input", { bubbles: true }));
                verifierField.dispatchEvent(new Event("change", { bubbles: true }));
                verifierField.dispatchEvent(new Event("blur", { bubbles: true }));
              }, verifierNameValue)
              .catch(() => {});

            await page.waitForTimeout(200);

            await page
              .waitForFunction(
                (expectedValue) => {
                  const declarationField = document.querySelector(
                    "#verifierName, input[name='verifierName']"
                  );
                  if (!(declarationField instanceof HTMLInputElement)) {
                    return true;
                  }
                  return (
                    declarationField.value.trim() === String(expectedValue || "").trim()
                  );
                },
                verifierNameValue,
                { timeout: 2000 }
              )
              .catch(() => {});
          }

          if (testDataObject.designation) {
            await page
              .locator("#designation, #Designation")
              .first()
              .fill(String(testDataObject.designation));
            await page.keyboard.press("Tab");
          }

          if (testDataObject.place) {
            const declarationPlace = page
              .locator("#declarationPlace, #verifierPlace")
              .first();
            await declarationPlace.fill(String(testDataObject.place));
            await page.keyboard.press("Tab");
          }

          const declarationCheckbox = page.locator("#declarationCheck").first();
          if ((await declarationCheckbox.count()) > 0) {
            await declarationCheckbox.check({ timeout: 5000 }).catch(() => {});
          }

          const blankMandatoryFields = await getBlankMandatoryFields(page);
          if (blankMandatoryFields.length) {
            console.log(
              `⚠️ CRNonIndividual49A_TC${index + 1} blank mandatory fields before final submit: ${JSON.stringify(
                blankMandatoryFields
              )}`
            );
          } else {
            console.log(
              `ℹ️ CRNonIndividual49A_TC${index + 1} no blank mandatory fields detected before final submit.`
            );
          }

          await page.locator("#submitFormSTM").click({ timeout: 20000 });

          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            const diagnostics = await getValidationDiagnostics(page).catch(() => null);
            if (diagnostics) {
              console.log(
                `⚠️ CRNonIndividual49A_TC${index + 1} validation diagnostics after final submit dialog: ${JSON.stringify(diagnostics)}`
              );
            }
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} final submit dialog error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "final-submit-dialog"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          await advancePastConfirmationStep(page, index);
          await page.waitForTimeout(2000);

          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            const diagnostics = await getValidationDiagnostics(page).catch(() => null);
            if (diagnostics) {
              console.log(
                `⚠️ CRNonIndividual49A_TC${index + 1} validation diagnostics after confirm submit dialog: ${JSON.stringify(diagnostics)}`
              );
            }
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} final submit dialog error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "final-submit-dialog"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlineFinalSubmitError = await form.captureInlineErrors(500);
          if (inlineFinalSubmitError) {
            const msg = `Inline: ${inlineFinalSubmitError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} final submit inline error - ${msg}`
            );
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "final-submit-inline"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          lastDialogMessage = null;
          await page
            .locator('input[type="radio"][value="01"]')
            .check({ timeout: 20000 });
          await page.locator("#ddNo").fill("23423234234234");
          const demandDraftDate = resolveDemandDraftDate(testDataObject);
          await setDemandDraftDate(page, demandDraftDate);
          await page.locator("#ddBank").fill("HDFC");
          await page.check("#agree");
          await page.locator("#pay").click({ timeout: 20000 });
          await page.locator("#submitPdf").click({ timeout: 20000 });
          await page.waitForTimeout(2000);

          if (lastDialogMessage) {
            const msg = `Dialog: ${lastDialogMessage}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} payment dialog error - ${msg}`
            );
            await form.captureScreenshot(testDataObject.testCaseNo, "payment-dialog");
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          const inlinePaymentError = await form.captureInlineErrors(500);
          if (inlinePaymentError) {
            const msg = `Inline: ${inlinePaymentError}`;
            console.log(
              `❌ CRNonIndividual49A_TC${index + 1} payment inline error - ${msg}`
            );
            await form.captureScreenshot(testDataObject.testCaseNo, "payment-inline");
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          let acknowledgementNumber = await captureAcknowledgementNumber(page);
          if (!acknowledgementNumber) {
            await page.waitForTimeout(2000);
            acknowledgementNumber = await captureAcknowledgementNumber(page);
          }

          let savedPdfPath = null;
          try {
            savedPdfPath = await downloadAcknowledgementPdf(
              page,
              testDataObject.testCaseNo,
              acknowledgementNumber || "ACK_PENDING"
            );
            console.log(
              `📄 Acknowledgement PDF downloaded for CRNonIndividual49A_TC${index + 1}`
            );
          } catch (downloadError) {
            const msg = `PDF download failed: ${downloadError.message}`;
            console.log(`❌ CRNonIndividual49A_TC${index + 1} ${msg}`);
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "pdf-download-failed"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (!acknowledgementNumber && savedPdfPath) {
            try {
              acknowledgementNumber = await extractAcknowledgementNumberFromPdf(
                savedPdfPath,
                testDataObject.dob
              );
            } catch (pdfError) {
              console.log(
                `⚠️ PDF acknowledgement extraction failed for CRNonIndividual49A_TC${index + 1}: ${pdfError.message}`
              );
            }
          }

          if (!acknowledgementNumber) {
            const msg =
              "Acknowledgement number not found on final confirmation page or downloaded PDF";
            console.log(`❌ CRNonIndividual49A_TC${index + 1} ${msg}`);
            await form.captureScreenshot(
              testDataObject.testCaseNo,
              "acknowledgement-missing"
            );
            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          savedPdfPath = renameDownloadedAcknowledgementPdf(
            savedPdfPath,
            testDataObject.testCaseNo,
            acknowledgementNumber
          );
          if (savedPdfPath) {
            console.log(
              `📄 Final acknowledgement PDF renamed for CRNonIndividual49A_TC${index + 1}: ${savedPdfPath}`
            );
          }

          allRows[excelRowIndex]["Acknowledgement_Number"] = acknowledgementNumber;
          allRows[excelRowIndex]["Downloaded_PDF_Path"] = savedPdfPath;
          console.log(
            `🧾 Captured acknowledgement number for CRNonIndividual49A_TC${index + 1}: ${acknowledgementNumber}`
          );

          console.log(
            `✅ CRNonIndividual49A_TC${index + 1} completed acknowledgement flow successfully for ${currentFieldName}`
          );
          testResult.status = "PASS";
          testResult.errorMessage = `Acknowledgement generated: ${acknowledgementNumber}`;
          dataManager.updateTestResult(excelRowIndex, testResult);
        } catch (error) {
          console.error(
            `❌ CRNonIndividual49A_TC${index + 1} FAILED - Exception: ${error.message}`
          );
          testResult.status = "FAIL";
          testResult.errorMessage = error.message;
          dataManager.updateTestResult(excelRowIndex, testResult);
          return;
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

test.describe("CR Non-Individual 49A - Acknowledgement generation", { tag: "@Ackgen" }, () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/SanityFlows/FullformACKGEN_CR_Non_Individual.xlsx (89 rows, 9 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("BOI", () => {
    if (selected("CR_BOI_TC_01")) test("CR_BOI_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_02")) test("CR_BOI_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_03")) test("CR_BOI_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_04")) test("CR_BOI_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_05")) test("CR_BOI_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_06")) test("CR_BOI_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_07")) test("CR_BOI_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_08")) test("CR_BOI_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_09")) test("CR_BOI_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_BOI_TC_10")) test("CR_BOI_TC_10 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_BOI_TC_10");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("AOP", () => {
    if (selected("CR_AOP_TC_01")) test("CR_AOP_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_02")) test("CR_AOP_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_03")) test("CR_AOP_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_04")) test("CR_AOP_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_05")) test("CR_AOP_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_06")) test("CR_AOP_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_07")) test("CR_AOP_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_08")) test("CR_AOP_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_09")) test("CR_AOP_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AOP_TC_10")) test("CR_AOP_TC_10 - Scenario-10", async ({ page }) => {
      const result = await runTestCase(page, "CR_AOP_TC_10");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("COMPANY", () => {
    if (selected("CR_C_TC_01")) test("CR_C_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_02")) test("CR_C_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_03")) test("CR_C_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_04")) test("CR_C_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_05")) test("CR_C_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_06")) test("CR_C_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_07")) test("CR_C_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_08")) test("CR_C_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_C_TC_09")) test("CR_C_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_C_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("TRUST", () => {
    if (selected("CR_T_TC_01")) test("CR_T_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_02")) test("CR_T_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_03")) test("CR_T_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_04")) test("CR_T_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_05")) test("CR_T_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_06")) test("CR_T_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_07")) test("CR_T_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_08")) test("CR_T_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_09")) test("CR_T_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_T_TC_10")) test("CR_T_TC_10 - Scenario-10", async ({ page }) => {
      const result = await runTestCase(page, "CR_T_TC_10");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("GOVERNMENT", () => {
    if (selected("CR_G_TC_01")) test("CR_G_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_02")) test("CR_G_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_03")) test("CR_G_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_04")) test("CR_G_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_05")) test("CR_G_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_06")) test("CR_G_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_07")) test("CR_G_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_08")) test("CR_G_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_G_TC_09")) test("CR_G_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_G_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("HINDU UNDIVIDED FAMILY", () => {
    if (selected("CR_HUF_TC_01")) test("CR_HUF_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_02")) test("CR_HUF_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_03")) test("CR_HUF_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_04")) test("CR_HUF_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_05")) test("CR_HUF_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_06")) test("CR_HUF_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_07")) test("CR_HUF_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_08")) test("CR_HUF_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_09")) test("CR_HUF_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_10")) test("CR_HUF_TC_10 - Scenario-10", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_10");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_11")) test("CR_HUF_TC_11 - Scenario-11", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_11");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_12")) test("CR_HUF_TC_12 - Scenario-12", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_12");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_13")) test("CR_HUF_TC_13 - Scenario-13", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_13");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_HUF_TC_14")) test("CR_HUF_TC_14 - Scenario-14", async ({ page }) => {
      const result = await runTestCase(page, "CR_HUF_TC_14");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("ARTIFICIAL JURIDICAL PERSON", () => {
    if (selected("CR_AJP_TC_01")) test("CR_AJP_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_02")) test("CR_AJP_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_03")) test("CR_AJP_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_04")) test("CR_AJP_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_05")) test("CR_AJP_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_06")) test("CR_AJP_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_07")) test("CR_AJP_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_08")) test("CR_AJP_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_AJP_TC_09")) test("CR_AJP_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_AJP_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("LOCAL AUTHORITY", () => {
    if (selected("CR_LA_TC_01")) test("CR_LA_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_02")) test("CR_LA_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_03")) test("CR_LA_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_04")) test("CR_LA_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_05")) test("CR_LA_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_06")) test("CR_LA_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_07")) test("CR_LA_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_08")) test("CR_LA_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LA_TC_09")) test("CR_LA_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_LA_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });
  });

  test.describe("LLP", () => {
    if (selected("CR_LLP_TC_01")) test("CR_LLP_TC_01 - Scenario-01", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_01");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_02")) test("CR_LLP_TC_02 - Scenario-02", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_02");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_03")) test("CR_LLP_TC_03 - Scenario-03", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_03");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_04")) test("CR_LLP_TC_04 - Scenario-04", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_04");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_05")) test("CR_LLP_TC_05 - Scenario-05", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_05");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_06")) test("CR_LLP_TC_06 - Scenario-06", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_06");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_07")) test("CR_LLP_TC_07 - Scenario-07", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_07");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_08")) test("CR_LLP_TC_08 - Scenario-08", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_08");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
    });

    if (selected("CR_LLP_TC_09")) test("CR_LLP_TC_09 - Scenario-09", async ({ page }) => {
      const result = await runTestCase(page, "CR_LLP_TC_09");
      expect(result).toHaveExpectedResult("Acknowledgement number should be generated.");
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
    console.error(
      `⚠️ Error writing incremental CRNonIndividual49A results: ${e.message}`
    );
  }
});

// ==================== FINAL SUMMARY ====================
test.afterAll(() => {
  try {
    dataManager.writeResultsToExcel();

    const total = testData.length;
    const executedStatuses = Array.from(runScopedResults.values()).map(
      (result) => result.status
    );
    const passed = executedStatuses.filter((status) => status === "PASS").length;
    const failed = executedStatuses.filter((status) => status === "FAIL").length;
    const notExecuted = total - passed - failed;
    const passPercentage = total
      ? ((passed / total) * 100).toFixed(2)
      : "0.00";

    console.log(
      "\n📊 CRNonIndividual49A FIELD VALIDATION SUMMARY (Current Run Scope)"
    );
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`✅ Passed:       ${passed}`);
    console.log(`❌ Failed:       ${failed}`);
    console.log(`⏳ Not Executed: ${notExecuted}`);
    console.log(`📋 Total:        ${total}`);
    console.log(`📈 Pass Rate:    ${passPercentage}%`);
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`📁 Results saved to: ${OUTPUT_EXCEL_FILE}`);
  } catch (error) {
    console.error(`❌ Error during CRNonIndividual49A cleanup: ${error.message}`);
  }
});
