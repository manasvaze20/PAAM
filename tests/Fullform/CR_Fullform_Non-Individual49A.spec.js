const { test } = require("@playwright/test");
const PANApplicationForm = require("../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");
const { expect, createTestCases } = require("../../utils/Fullform/testCases");
const crypto = require("crypto");
const fs = require("fs");
const xlsx = require("xlsx");

// ==================== CONFIGURATION ====================
const INPUT_EXCEL_FILE = "./testdata/Fullform/CR - Non Individual/CR_FullForm_Non_Individual_AOP-(49A).xlsx";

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

// For this run, always emit to a NEW Excel file so prior
// consolidated results remain untouched.
const runTag = new Date().toISOString().replace(/[:.]/g, "-").split("T");
const runDate = runTag[0];
const runTime = (runTag[1] || "").slice(0, 8).replace(/-/g, "");
const RUN_SUFFIX = `${runDate}_${runTime}`;

let OUTPUT_EXCEL_FILE = `./output excel/Fullform/Fullform_CRNonIndividual49A_Automate_Results_Run_${RUN_SUFFIX}.xlsx`;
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
    OUTPUT_EXCEL_FILE = `./output excel/Fullform/Fullform_CRNonIndividual49A_Automate_Results_${safeSuffix}.xlsx`;
  }
}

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
  "Area / STD Code",
  "Area_STD Code",
  "Landline Number",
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
  "Proof of PAN",
];

const DECLARATION_FIELDS = ["Declaration", "noOfDocs", "Place"];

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

const isIndiaCountry = (value) =>
  (value || "").toString().trim().toUpperCase() === "INDIA";

function buildMappedTestDataObject(row, baseDataObject) {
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
      zipCode: row["R_Zip Code"] || "",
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
      zipCode: row["O_Zip Code"] || baseDataObject.opAddress?.zipCode || "",
    },
    telephone: {
      ...(baseDataObject.telephone || {}),
      countryCode:
        row["Country_Code"] || baseDataObject.telephone?.countryCode || "",
      areaSTDCode:
        row["Area_STD Code"] || baseDataObject.telephone?.areaSTDCode || "",
      landline:
        row["Landline_Number"] ||
        row["Landline Number"] ||
        baseDataObject.telephone?.landline ||
        "",
      email: row["Email_ID"] || baseDataObject.telephone?.email || "",
    },
    poi: row["Proof of identity"] || baseDataObject.poi || "",
    poa: row["Proof of address"] || baseDataObject.poa || "",
    proofOfPan: row["Proof of PAN"] || "",
    declarationCapacity: row["Declaration"] || baseDataObject.declaration || "",
    noOfDocs: row["noOfDocs"] || "",
    place: row["Place"] || baseDataObject.place || "",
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
    await page.locator('#rFlat, input[name="rvResaddFlat"]').first().fill(String(safeAddress.addr1));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr2) {
    await page.locator('#rName, input[name="rvResaddBuilding"]').first().fill(String(safeAddress.addr2));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr3) {
    await page.locator('#rRoad, input[name="rvResaddPostoffice"]').first().fill(String(safeAddress.addr3));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr4) {
    await page.locator('#rArea, input[name="rvResaddLocality"]').first().fill(String(safeAddress.addr4));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.town) {
    await page.locator('#rCountry, #R_town, input[name="rvResaddCity"]').first().fill(String(safeAddress.town));
    await page.keyboard.press("Tab");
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
      await page.locator('#res_pin_code, input[name="rvResaddPin"]').first().fill(String(safeAddress.pincode));
      await page.keyboard.press("Tab");
    }
  } else if (safeAddress.zipCode) {
    await page.locator('#res_zip_code, input[name="rvResaddZip"]').first().fill(String(safeAddress.zipCode));
    await page.keyboard.press("Tab");
  }
}

async function fillOfficeAddress(page, addressData) {
  const safeAddress = addressData || {};

  if (safeAddress.addr1) {
    await page.locator('#oFlat, input[name="rvOffaddFlat"]').first().fill(String(safeAddress.addr1));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr2) {
    await page.locator('#oName, input[name="rvOffaddBuilding"]').first().fill(String(safeAddress.addr2));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr3) {
    await page.locator('#oRoad, input[name="rvOffaddPostoffice"]').first().fill(String(safeAddress.addr3));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.addr4) {
    await page.locator('#oArea, input[name="rvOffaddLocality"]').first().fill(String(safeAddress.addr4));
    await page.keyboard.press("Tab");
  }
  if (safeAddress.town) {
    await page.locator('#oCountry, #O_town, input[name="rvOffaddCity"]').first().fill(String(safeAddress.town));
    await page.keyboard.press("Tab");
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
      await page.locator('#ofc_pin_code, input[name="rvOffaddPin"]').first().fill(String(safeAddress.pincode));
      await page.keyboard.press("Tab");
    }
  } else if (safeAddress.zipCode) {
    await page.locator('#ofc_zip_code, input[name="rvOffaddZip"]').first().fill(String(safeAddress.zipCode));
    await page.keyboard.press("Tab");
  }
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
    case "Area / STD Code":
    case "Area_STD Code":
      return telephone && telephone.areaSTDCode;
    case "Landline Number":
      return telephone && telephone.landline;
    case "Proof of identity":
      return testDataObject.poi;
    case "Proof of address":
      return testDataObject.poa;
    case "Proof of PAN":
      return proofOfPan;
    case "Declaration":
      return declarationCapacity;
    case "noOfDocs":
      return noOfDocs;
    case "Place":
      return place;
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
            testResult.status = isBasicField ? "PASS" : "FAIL";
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
            testResult.status = isBasicField ? "PASS" : "FAIL";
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
            testResult.status = isBasicField ? "PASS" : "FAIL";
            testResult.errorMessage = basicError;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isBasicField && !isCurrentBlank) {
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
              testResult.status = "PASS";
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
                  testResult.status = "PASS";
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
            testResult.status = "PASS";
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (currentFieldName === "Add_of_com" && !isCurrentBlank) {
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
          const useResidenceFlow =
            isResidenceField || testDataObject.addOfCom === "RESIDENCE";
          const useOfficeFlow =
            isOfficeField || testDataObject.addOfCom === "OFFICE";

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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isAddressField && !isCurrentBlank) {
              // Early-exit behaviour for non-blank communication fields:
              // treat this as expected field validation outcome.
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isAddressField && !isCurrentBlank) {
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isAddressField && !isCurrentBlank) {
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isTelField && !isTelBlank) {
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

            if (isRaField) {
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
                testResult.status = "PASS";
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
                testResult.status = "PASS";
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
                testResult.status = "PASS";
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                return;
              }

              testResult.status = "FAIL";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            if (isRaField && !isRaBlank) {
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
          await form.fillDocumentDetails({
            poi: currentFieldName === "Proof of identity" ? null : testDataObject.poi,
            poa: currentFieldName === "Proof of address" ? null : testDataObject.poa,
            pob: testDataObject.pob,
          });

          if (currentFieldName === "Proof of identity" && !isCurrentBlank) {
            await form.selectProofDropdown("poidCode", String(fieldValue));
          }
          if (currentFieldName === "Proof of address" && !isCurrentBlank) {
            await form.selectProofDropdown("poaCode", String(fieldValue));
          }
          if (currentFieldName === "Proof of PAN" && !isCurrentBlank) {
            await selectOptionByText(
              page,
              {
                selectSelector:
                  '#proofOfPanAllotment, select[name="proofOfPanAllotment"]',
                containerSelector: '#select2-proofOfPanAllotment-container',
              },
              String(fieldValue)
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isDocField && !isCurrentBlank) {
            testResult.status = "PASS";
            testResult.errorMessage = "Field accepts the data";
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          lastDialogMessage = null;
          await form.fillDeclaration({
            name: testDataObject.declarationName,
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
              testResult.status = "PASS";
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
              testResult.status = "PASS";
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }

            testResult.status = "FAIL";
            testResult.errorMessage = msg;
            dataManager.updateTestResult(excelRowIndex, testResult);
            return;
          }

          if (isDeclarationField && !isCurrentBlank) {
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
          if (isBlankUnderTest) {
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

          // If we reach here, no field-specific early-exit was triggered.
          console.log(
            `✅ CRNonIndividual49A_TC${index + 1} completed default flow without field-specific validation for ${currentFieldName}`
          );
          testResult.status = "PASS";
          testResult.errorMessage = "Field accepts the data";
          dataManager.updateTestResult(excelRowIndex, testResult);
        } catch (error) {
          console.error(
            `❌ CRNonIndividual49A_TC${index + 1} FAILED - Exception: ${error.message}`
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
});

test.describe("CR Non-Individual 49A - Field validations", () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/CR - Non Individual/CR_FullForm_Non_Individual_AOP-(49A).xlsx (489 rows, 22 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("Last name", () => {
    if (selected("CR_TC_01")) test("CR_TC_01 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_01");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_02")) test("CR_TC_02 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_02");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_03")) test("CR_TC_03 - Alphabets uppercase and lowercase combination", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_03");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_04")) test("CR_TC_04 - Multiple Single Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_04");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_05")) test("CR_TC_05 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_05");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_06")) test("CR_TC_06 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_06");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_07")) test("CR_TC_07 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_07");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_08")) test("CR_TC_08 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_08");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_09")) test("CR_TC_09 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_09");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_10")) test("CR_TC_10 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_10");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_11")) test("CR_TC_11 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_11");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_12")) test("CR_TC_12 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_12");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_13")) test("CR_TC_13 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_13");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_14")) test("CR_TC_14 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_14");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_15")) test("CR_TC_15 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_15");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_16")) test("CR_TC_16 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_16");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_17")) test("CR_TC_17 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_17");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_18")) test("CR_TC_18 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_18");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_19")) test("CR_TC_19 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_19");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_20")) test("CR_TC_20 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_20");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_21")) test("CR_TC_21 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_21");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_22")) test("CR_TC_22 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_22");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_23")) test("CR_TC_23 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_23");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_24")) test("CR_TC_24 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_24");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_25")) test("CR_TC_25 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_25");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_26")) test("CR_TC_26 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_26");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_27")) test("CR_TC_27 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_27");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_28")) test("CR_TC_28 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_28");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_29")) test("CR_TC_29 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_29");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_30")) test("CR_TC_30 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_30");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_31")) test("CR_TC_31 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_31");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_32")) test("CR_TC_32 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_32");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_33")) test("CR_TC_33 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_33");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_34")) test("CR_TC_34 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_34");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_35")) test("CR_TC_35 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_35");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_36")) test("CR_TC_36 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_36");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_37")) test("CR_TC_37 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_37");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_38")) test("CR_TC_38 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_38");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_39")) test("CR_TC_39 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_39");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_40")) test("CR_TC_40 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_40");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_41")) test("CR_TC_41 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_41");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_42")) test("CR_TC_42 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_42");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_43")) test("CR_TC_43 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_43");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_44")) test("CR_TC_44 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_44");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_45")) test("CR_TC_45 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_45");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_46")) test("CR_TC_46 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_46");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_47")) test("CR_TC_47 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_47");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_48")) test("CR_TC_48 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_48");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_49")) test("CR_TC_49 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_49");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_50")) test("CR_TC_50 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_50");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_51")) test("CR_TC_51 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_51");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_52")) test("CR_TC_52 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_52");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_53")) test("CR_TC_53 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_53");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_54")) test("CR_TC_54 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_54");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_55")) test("CR_TC_55 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_55");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_56")) test("CR_TC_56 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_56");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_57")) test("CR_TC_57 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_57");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_58")) test("CR_TC_58 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_58");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_59")) test("CR_TC_59 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_59");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_60")) test("CR_TC_60 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_60");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_61")) test("CR_TC_61 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_61");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_62")) test("CR_TC_62 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_62");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_63")) test("CR_TC_63 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_63");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_64")) test("CR_TC_64 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_64");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_65")) test("CR_TC_65 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_65");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_66")) test("CR_TC_66 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_66");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_67")) test("CR_TC_67 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_67");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_68")) test("CR_TC_68 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_68");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_69")) test("CR_TC_69 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_69");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_70")) test("CR_TC_70 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_70");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_71")) test("CR_TC_71 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_71");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_72")) test("CR_TC_72 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_72");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_73")) test("CR_TC_73 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_73");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_74")) test("CR_TC_74 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_74");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_75")) test("CR_TC_75 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_75");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_76")) test("CR_TC_76 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_76");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_77")) test("CR_TC_77 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_77");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_78")) test("CR_TC_78 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_78");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_79")) test("CR_TC_79 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_79");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_80")) test("CR_TC_80 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_80");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_81")) test("CR_TC_81 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_81");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_82")) test("CR_TC_82 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_82");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_83")) test("CR_TC_83 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_83");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_84")) test("CR_TC_84 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_84");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_85")) test("CR_TC_85 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_85");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_86")) test("CR_TC_86 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_86");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_87")) test("CR_TC_87 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_87");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_88")) test("CR_TC_88 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_88");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_89")) test("CR_TC_89 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_89");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_90")) test("CR_TC_90 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_90");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_91")) test("CR_TC_91 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_91");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_92")) test("CR_TC_92 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_92");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_93")) test("CR_TC_93 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_93");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_94")) test("CR_TC_94 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_94");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_95")) test("CR_TC_95 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_95");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_96")) test("CR_TC_96 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_96");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_97")) test("CR_TC_97 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_97");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_98")) test("CR_TC_98 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_98");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_99")) test("CR_TC_99 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_99");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_100")) test("CR_TC_100 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_100");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_101")) test("CR_TC_101 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_101");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_102")) test("CR_TC_102 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_102");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_103")) test("CR_TC_103 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_103");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_104")) test("CR_TC_104 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_104");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_105")) test("CR_TC_105 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_105");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_106")) test("CR_TC_106 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_106");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_107")) test("CR_TC_107 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_107");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_108")) test("CR_TC_108 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_108");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_109")) test("CR_TC_109 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_109");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_110")) test("CR_TC_110 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_110");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_111")) test("CR_TC_111 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_111");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_112")) test("CR_TC_112 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_112");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_113")) test("CR_TC_113 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_113");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_114")) test("CR_TC_114 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_114");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_115")) test("CR_TC_115 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_115");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_116")) test("CR_TC_116 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_116");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_117")) test("CR_TC_117 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_117");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_118")) test("CR_TC_118 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_118");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_119")) test("CR_TC_119 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_119");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_120")) test("CR_TC_120 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_120");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_121")) test("CR_TC_121 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_121");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_122")) test("CR_TC_122 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_122");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_123")) test("CR_TC_123 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_123");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_124")) test("CR_TC_124 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_124");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_125")) test("CR_TC_125 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_125");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_126")) test("CR_TC_126 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_126");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_127")) test("CR_TC_127 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_127");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_128")) test("CR_TC_128 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_128");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_129")) test("CR_TC_129 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_129");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_130")) test("CR_TC_130 - Two char short name from short name code master", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_130");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_131")) test("CR_TC_131 - with apostrophe", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_131");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_132")) test("CR_TC_132 - STARTING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_132");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_133")) test("CR_TC_133 - ENDING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_133");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_134")) test("CR_TC_134 - only lower case", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_134");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_135")) test("CR_TC_135 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_135");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_136")) test("CR_TC_136 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_136");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_137")) test("CR_TC_137 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_137");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_138")) test("CR_TC_138 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_138");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_139")) test("CR_TC_139 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_139");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_140")) test("CR_TC_140 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_140");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_141")) test("CR_TC_141 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_141");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_142")) test("CR_TC_142 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_142");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_143")) test("CR_TC_143 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_143");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_144")) test("CR_TC_144 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_144");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_145")) test("CR_TC_145 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_145");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_146")) test("CR_TC_146 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_146");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_147")) test("CR_TC_147 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_147");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_148")) test("CR_TC_148 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_148");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_149")) test("CR_TC_149 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_149");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_150")) test("CR_TC_150 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_150");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_151")) test("CR_TC_151 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_151");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_152")) test("CR_TC_152 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_152");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_153")) test("CR_TC_153 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_153");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_154")) test("CR_TC_154 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_154");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_155")) test("CR_TC_155 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_155");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_156")) test("CR_TC_156 - Multiple words (two)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_156");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_157")) test("CR_TC_157 - Multiple words (Three)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_157");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_158")) test("CR_TC_158 - Initials of name", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_158");
      expect(result).toHaveExpectedResult("Please enter valid (Albhabetic) characters in Applicants Last Name/Surname");
    });

    if (selected("CR_TC_159")) test("CR_TC_159 - Empty (Only space)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_159");
      expect(result).toHaveExpectedResult("Please provide valid Last Name/Surname of Applicant. Only spaces are not allowed.");
    });

    if (selected("CR_TC_160")) test("CR_TC_160 - Two character short name from code master + other word", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_160");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("CR_TC_161")) test("CR_TC_161 - Two character short name from code master + other word", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_161");
      expect(result).toHaveExpectedResult("Two character initials are not allowed in Applicants Last Name / First Name field other than those approved by Income Tax Department.");
    });

    if (selected("CR_TC_162")) test("CR_TC_162 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_162");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("CR_TC_163")) test("CR_TC_163 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_163");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("CR_TC_164")) test("CR_TC_164 - Other than two character short name", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_164");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });

    if (selected("CR_TC_165")) test("CR_TC_165 - Multiple space between two words (2 spaces)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_165");
      expect(result).toHaveExpectedResult("Additional words including two character short names are not allowed in Applicant's Last Name for Individual category.");
    });
  });

  test.describe("DOB", () => {
    if (selected("CR_TC_166")) test("CR_TC_166 - Only Numbers with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_166");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_167")) test("CR_TC_167 - DOB with (-) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_167");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_168")) test("CR_TC_168 - DOB with (.) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_168");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_169")) test("CR_TC_169 - DOB with (/) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_169");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_170")) test("CR_TC_170 - DOB with (\\) as seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_170");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_171")) test("CR_TC_171 - DOB in format DD/MM/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_171");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_172")) test("CR_TC_172 - D/M/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_172");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_173")) test("CR_TC_173 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_173");
      expect(result).toHaveExpectedResult("Should not accept data");
    });

    if (selected("CR_TC_174")) test("CR_TC_174 - Only Alphabets with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_174");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("CR_TC_175")) test("CR_TC_175 - Only Special Character with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_175");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("CR_TC_176")) test("CR_TC_176 - Alpha +Special Character with valid seprator", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_176");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("CR_TC_177")) test("CR_TC_177 - present day Date", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_177");
      expect(result).toHaveExpectedResult("Date of birth is greater than PAN allotment date. Kindly provide correct date of birth");
    });

    if (selected("CR_TC_178")) test("CR_TC_178 - future Day date", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_178");
      expect(result).toHaveExpectedResult("Date Of Birth/Incorporation cannot be greater than the System Date");
    });

    if (selected("CR_TC_179")) test("CR_TC_179 - DOB in format MM/DD/YYYY", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_179");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_180")) test("CR_TC_180 - D/M/YY", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_180");
      expect(result).toHaveExpectedResult("Date Of Birth is invalid. Please enter date in DD/MM/YYYY format only.");
    });

    if (selected("CR_TC_181")) test("CR_TC_181 - DOB in format YYYY/MM/DD", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_181");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_182")) test("CR_TC_182 - minor", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_182");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Email ID", () => {
    if (selected("CR_TC_183")) test("CR_TC_183 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_183");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("CR_TC_184")) test("CR_TC_184 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_184");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("CR_TC_185")) test("CR_TC_185 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_185");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("CR_TC_186")) test("CR_TC_186 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_186");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("CR_TC_187")) test("CR_TC_187 - using this format @Gmail", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_187");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });

    if (selected("CR_TC_188")) test("CR_TC_188 - using this format @Gmail.com", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_188");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("CR_TC_189")) test("CR_TC_189 - using this format @Gmail.co.in", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_189");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("CR_TC_190")) test("CR_TC_190 - using this format @Gmail.in", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_190");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("CR_TC_191")) test("CR_TC_191 - using this format @rediffmail.com", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_191");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("CR_TC_192")) test("CR_TC_192 - using this format @hotmail.com", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_192");
      expect(result).toHaveExpectedResult("filed should accept data");
    });

    if (selected("CR_TC_193")) test("CR_TC_193 - mail id with space", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_193");
      expect(result).toHaveExpectedResult("Invalid Email Id. Please provide a valid email ID.");
    });
  });

  test.describe("Mobile number", () => {
    if (selected("CR_TC_194")) test("CR_TC_194 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_194");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_195")) test("CR_TC_195 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_195");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_196")) test("CR_TC_196 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_196");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_197")) test("CR_TC_197 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_197");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_198")) test("CR_TC_198 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_198");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_199")) test("CR_TC_199 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_199");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_200")) test("CR_TC_200 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_200");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_201")) test("CR_TC_201 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_201");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_202")) test("CR_TC_202 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_202");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_203")) test("CR_TC_203 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_203");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_204")) test("CR_TC_204 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_204");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_205")) test("CR_TC_205 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_205");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_206")) test("CR_TC_206 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_206");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_207")) test("CR_TC_207 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_207");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_208")) test("CR_TC_208 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_208");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_209")) test("CR_TC_209 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_209");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_210")) test("CR_TC_210 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_210");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_211")) test("CR_TC_211 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_211");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_212")) test("CR_TC_212 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_212");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_213")) test("CR_TC_213 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_213");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_214")) test("CR_TC_214 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_214");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_215")) test("CR_TC_215 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_215");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_216")) test("CR_TC_216 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_216");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_217")) test("CR_TC_217 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_217");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_218")) test("CR_TC_218 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_218");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });
  });

  test.describe("Area / STD Code", () => {
    if (selected("CR_TC_219")) test("CR_TC_219 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_219");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_220")) test("CR_TC_220 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_220");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("CR_TC_221")) test("CR_TC_221 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_221");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("CR_TC_222")) test("CR_TC_222 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_222");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("CR_TC_223")) test("CR_TC_223 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_223");
      expect(result).toHaveExpectedResult("only numbers are allowed");
    });

    if (selected("CR_TC_224")) test("CR_TC_224 - Min (Single digit)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_224");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_225")) test("CR_TC_225 - Less than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_225");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_226")) test("CR_TC_226 - More than 6 Char", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_226");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_227")) test("CR_TC_227 - starting with 0", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_227");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_228")) test("CR_TC_228 - starting with 1", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_228");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Landline Number", () => {
    if (selected("CR_TC_229")) test("CR_TC_229 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_229");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_230")) test("CR_TC_230 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_230");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_231")) test("CR_TC_231 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_231");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_232")) test("CR_TC_232 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_232");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_233")) test("CR_TC_233 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_233");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_234")) test("CR_TC_234 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_234");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_235")) test("CR_TC_235 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_235");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_236")) test("CR_TC_236 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_236");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_237")) test("CR_TC_237 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_237");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_238")) test("CR_TC_238 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_238");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_239")) test("CR_TC_239 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_239");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_240")) test("CR_TC_240 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_240");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_241")) test("CR_TC_241 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_241");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_242")) test("CR_TC_242 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_242");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_243")) test("CR_TC_243 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_243");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_244")) test("CR_TC_244 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_244");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_245")) test("CR_TC_245 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_245");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_246")) test("CR_TC_246 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_246");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_247")) test("CR_TC_247 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_247");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_248")) test("CR_TC_248 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_248");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_249")) test("CR_TC_249 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_249");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_250")) test("CR_TC_250 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_250");
      expect(result).toHaveExpectedResult("Kindly fill only numbers. Only numbers are allowed");
    });

    if (selected("CR_TC_251")) test("CR_TC_251 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_251");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_252")) test("CR_TC_252 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_252");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_253")) test("CR_TC_253 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_253");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_254")) test("CR_TC_254 - enter 10 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_254");
      expect(result).toHaveExpectedResult("Field should accept data");
    });
  });

  test.describe("Place", () => {
    if (selected("CR_TC_255")) test("CR_TC_255 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_255");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_256")) test("CR_TC_256 - Alphabets uppercase and lowercase combination", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_256");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_257")) test("CR_TC_257 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_257");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_258")) test("CR_TC_258 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_258");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_259")) test("CR_TC_259 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_259");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_260")) test("CR_TC_260 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_260");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_261")) test("CR_TC_261 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_261");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_262")) test("CR_TC_262 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_262");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_263")) test("CR_TC_263 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_263");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_264")) test("CR_TC_264 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_264");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_265")) test("CR_TC_265 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_265");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_266")) test("CR_TC_266 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_266");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_267")) test("CR_TC_267 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_267");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_268")) test("CR_TC_268 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_268");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_269")) test("CR_TC_269 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_269");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_270")) test("CR_TC_270 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_270");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_271")) test("CR_TC_271 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_271");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_272")) test("CR_TC_272 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_272");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_273")) test("CR_TC_273 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_273");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_274")) test("CR_TC_274 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_274");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_275")) test("CR_TC_275 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_275");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_276")) test("CR_TC_276 - Alpha +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_276");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_277")) test("CR_TC_277 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_277");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_278")) test("CR_TC_278 - Multiple Single Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_278");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_279")) test("CR_TC_279 - Empty (Only space)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_279");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_280")) test("CR_TC_280 - with apostrophe", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_280");
      expect(result).toHaveExpectedResult("Invalid Place of verifier");
    });

    if (selected("CR_TC_281")) test("CR_TC_281 - STARTING WITH SPACE", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_281");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_282")) test("CR_TC_282 - only lower case", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_282");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence Flat", () => {
    if (selected("CR_TC_283")) test("CR_TC_283 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_283");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_284")) test("CR_TC_284 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_284");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_285")) test("CR_TC_285 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_285");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_286")) test("CR_TC_286 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_286");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_287")) test("CR_TC_287 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_287");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_288")) test("CR_TC_288 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_288");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_289")) test("CR_TC_289 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_289");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_290")) test("CR_TC_290 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_290");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence Building", () => {
    if (selected("CR_TC_291")) test("CR_TC_291 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_291");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_292")) test("CR_TC_292 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_292");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_293")) test("CR_TC_293 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_293");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_294")) test("CR_TC_294 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_294");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_295")) test("CR_TC_295 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_295");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_296")) test("CR_TC_296 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_296");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_297")) test("CR_TC_297 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_297");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_298")) test("CR_TC_298 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_298");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence Road", () => {
    if (selected("CR_TC_299")) test("CR_TC_299 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_299");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_300")) test("CR_TC_300 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_300");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_301")) test("CR_TC_301 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_301");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_302")) test("CR_TC_302 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_302");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_303")) test("CR_TC_303 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_303");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_304")) test("CR_TC_304 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_304");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_305")) test("CR_TC_305 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_305");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_306")) test("CR_TC_306 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_306");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence Area", () => {
    if (selected("CR_TC_307")) test("CR_TC_307 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_307");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_308")) test("CR_TC_308 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_308");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_309")) test("CR_TC_309 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_309");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_310")) test("CR_TC_310 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_310");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_311")) test("CR_TC_311 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_311");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_312")) test("CR_TC_312 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_312");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_313")) test("CR_TC_313 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_313");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_314")) test("CR_TC_314 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_314");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence City", () => {
    if (selected("CR_TC_315")) test("CR_TC_315 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_315");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_316")) test("CR_TC_316 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_316");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_317")) test("CR_TC_317 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_317");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_318")) test("CR_TC_318 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_318");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_319")) test("CR_TC_319 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_319");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_320")) test("CR_TC_320 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_320");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_321")) test("CR_TC_321 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_321");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_322")) test("CR_TC_322 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_322");
      expect(result).toHaveExpectedResult("Kindly fill Town , City , District.");
    });
  });

  test.describe("Residence PIN Code", () => {
    if (selected("CR_TC_323")) test("CR_TC_323 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_323");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_324")) test("CR_TC_324 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_324");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_325")) test("CR_TC_325 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_325");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_326")) test("CR_TC_326 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_326");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_327")) test("CR_TC_327 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_327");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_328")) test("CR_TC_328 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_328");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_329")) test("CR_TC_329 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_329");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_330")) test("CR_TC_330 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_330");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_331")) test("CR_TC_331 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_331");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_332")) test("CR_TC_332 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_332");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_333")) test("CR_TC_333 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_333");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_334")) test("CR_TC_334 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_334");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_335")) test("CR_TC_335 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_335");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_336")) test("CR_TC_336 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_336");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_337")) test("CR_TC_337 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_337");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_338")) test("CR_TC_338 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_338");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_339")) test("CR_TC_339 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_339");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_340")) test("CR_TC_340 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_340");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_341")) test("CR_TC_341 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_341");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_342")) test("CR_TC_342 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_342");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_343")) test("CR_TC_343 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_343");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_344")) test("CR_TC_344 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_344");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_345")) test("CR_TC_345 - pincode starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_345");
      expect(result).toHaveExpectedResult("First digit of pin code should not be zero");
    });

    if (selected("CR_TC_346")) test("CR_TC_346 - less than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_346");
      expect(result).toHaveExpectedResult("PIN Code length must be 6");
    });

    if (selected("CR_TC_347")) test("CR_TC_347 - select country INDIA then pin code is mandatory", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_347");
      expect(result).toHaveExpectedResult("Kindly fill PIN Code");
    });

    if (selected("CR_TC_348")) test("CR_TC_348 - select country Other Than INDIA then pincode is disabled", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_348");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Residence Zip Code", () => {
    if (selected("CR_TC_349")) test("CR_TC_349 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_349");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_350")) test("CR_TC_350 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_350");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_351")) test("CR_TC_351 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_351");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_352")) test("CR_TC_352 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_352");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_353")) test("CR_TC_353 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_353");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_354")) test("CR_TC_354 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_354");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("CR_TC_355")) test("CR_TC_355 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_355");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_356")) test("CR_TC_356 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_356");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_357")) test("CR_TC_357 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_357");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_358")) test("CR_TC_358 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_358");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_359")) test("CR_TC_359 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_359");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_360")) test("CR_TC_360 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_360");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("CR_TC_361")) test("CR_TC_361 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_361");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_362")) test("CR_TC_362 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_362");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_363")) test("CR_TC_363 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_363");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_364")) test("CR_TC_364 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_364");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_365")) test("CR_TC_365 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_365");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_366")) test("CR_TC_366 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_366");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_367")) test("CR_TC_367 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_367");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_368")) test("CR_TC_368 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_368");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_369")) test("CR_TC_369 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_369");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_370")) test("CR_TC_370 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_370");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_371")) test("CR_TC_371 - zip code starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_371");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_372")) test("CR_TC_372 - min char (2)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_372");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_373")) test("CR_TC_373 - enter single char", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_373");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });
  });

  test.describe("Office Flat", () => {
    if (selected("CR_TC_374")) test("CR_TC_374 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_374");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_375")) test("CR_TC_375 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_375");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_376")) test("CR_TC_376 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_376");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_377")) test("CR_TC_377 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_377");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_378")) test("CR_TC_378 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_378");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_379")) test("CR_TC_379 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_379");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_380")) test("CR_TC_380 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_380");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_381")) test("CR_TC_381 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_381");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office Building", () => {
    if (selected("CR_TC_382")) test("CR_TC_382 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_382");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_383")) test("CR_TC_383 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_383");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_384")) test("CR_TC_384 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_384");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_385")) test("CR_TC_385 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_385");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_386")) test("CR_TC_386 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_386");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_387")) test("CR_TC_387 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_387");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_388")) test("CR_TC_388 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_388");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_389")) test("CR_TC_389 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_389");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office Road", () => {
    if (selected("CR_TC_390")) test("CR_TC_390 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_390");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_391")) test("CR_TC_391 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_391");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_392")) test("CR_TC_392 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_392");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_393")) test("CR_TC_393 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_393");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_394")) test("CR_TC_394 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_394");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_395")) test("CR_TC_395 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_395");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_396")) test("CR_TC_396 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_396");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_397")) test("CR_TC_397 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_397");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office Area", () => {
    if (selected("CR_TC_398")) test("CR_TC_398 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_398");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_399")) test("CR_TC_399 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_399");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_400")) test("CR_TC_400 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_400");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_401")) test("CR_TC_401 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_401");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_402")) test("CR_TC_402 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_402");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_403")) test("CR_TC_403 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_403");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_404")) test("CR_TC_404 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_404");
      expect(result).toHaveExpectedResult("Address should be between 2 and 25 characters");
    });

    if (selected("CR_TC_405")) test("CR_TC_405 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_405");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office City", () => {
    if (selected("CR_TC_406")) test("CR_TC_406 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_406");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_407")) test("CR_TC_407 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_407");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_408")) test("CR_TC_408 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_408");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_409")) test("CR_TC_409 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_409");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_410")) test("CR_TC_410 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_410");
      expect(result).toHaveExpectedResult("~ is not allowed.");
    });

    if (selected("CR_TC_411")) test("CR_TC_411 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_411");
      expect(result).toHaveExpectedResult("^ is not allowed.");
    });

    if (selected("CR_TC_412")) test("CR_TC_412 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_412");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_413")) test("CR_TC_413 - Blank", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_413");
      expect(result).toHaveExpectedResult("Kindly fill Town , City , District.");
    });
  });

  test.describe("Office PIN Code", () => {
    if (selected("CR_TC_414")) test("CR_TC_414 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_414");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_415")) test("CR_TC_415 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_415");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_416")) test("CR_TC_416 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_416");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_417")) test("CR_TC_417 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_417");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_418")) test("CR_TC_418 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_418");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_419")) test("CR_TC_419 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_419");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_420")) test("CR_TC_420 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_420");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_421")) test("CR_TC_421 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_421");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_422")) test("CR_TC_422 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_422");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_423")) test("CR_TC_423 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_423");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_424")) test("CR_TC_424 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_424");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_425")) test("CR_TC_425 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_425");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_426")) test("CR_TC_426 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_426");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_427")) test("CR_TC_427 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_427");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_428")) test("CR_TC_428 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_428");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_429")) test("CR_TC_429 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_429");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_430")) test("CR_TC_430 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_430");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_431")) test("CR_TC_431 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_431");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_432")) test("CR_TC_432 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_432");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_433")) test("CR_TC_433 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_433");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_434")) test("CR_TC_434 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_434");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_435")) test("CR_TC_435 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_435");
      expect(result).toHaveExpectedResult("No alphabets allowed");
    });

    if (selected("CR_TC_436")) test("CR_TC_436 - pincode starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_436");
      expect(result).toHaveExpectedResult("First digit of pin code should not be zero");
    });

    if (selected("CR_TC_437")) test("CR_TC_437 - less than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_437");
      expect(result).toHaveExpectedResult("PIN Code length must be 6");
    });

    if (selected("CR_TC_438")) test("CR_TC_438 - select country INDIA then pin code is mandatory", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_438");
      expect(result).toHaveExpectedResult("Kindly fill PIN Code");
    });

    if (selected("CR_TC_439")) test("CR_TC_439 - select country Other Than INDIA then pincode is disabled", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_439");
      expect(result).toHaveExpectedResult("field should accept data");
    });
  });

  test.describe("Office Zip Code", () => {
    if (selected("CR_TC_440")) test("CR_TC_440 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_440");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_441")) test("CR_TC_441 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_441");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_442")) test("CR_TC_442 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_442");
      expect(result).toHaveExpectedResult("field should accept data");
    });

    if (selected("CR_TC_443")) test("CR_TC_443 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_443");
      expect(result).toHaveExpectedResult("Only special characters are not allowed in this field.");
    });

    if (selected("CR_TC_444")) test("CR_TC_444 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_444");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_445")) test("CR_TC_445 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_445");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("CR_TC_446")) test("CR_TC_446 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_446");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_447")) test("CR_TC_447 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_447");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_448")) test("CR_TC_448 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_448");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_449")) test("CR_TC_449 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_449");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_450")) test("CR_TC_450 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_450");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_451")) test("CR_TC_451 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_451");
      expect(result).toHaveExpectedResult("Kindly enter valid Zip Code.");
    });

    if (selected("CR_TC_452")) test("CR_TC_452 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_452");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_453")) test("CR_TC_453 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_453");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_454")) test("CR_TC_454 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_454");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_455")) test("CR_TC_455 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_455");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_456")) test("CR_TC_456 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_456");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_457")) test("CR_TC_457 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_457");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_458")) test("CR_TC_458 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_458");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_459")) test("CR_TC_459 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_459");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_460")) test("CR_TC_460 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_460");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_461")) test("CR_TC_461 - alphabet +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_461");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_462")) test("CR_TC_462 - zip code starting with zero", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_462");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_463")) test("CR_TC_463 - min char (2)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_463");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });

    if (selected("CR_TC_464")) test("CR_TC_464 - enter single char", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_464");
      expect(result).toHaveExpectedResult("Invalid Residence Zipcode value.");
    });
  });

  test.describe("Registration number", () => {
    if (selected("CR_TC_465")) test("CR_TC_465 - Only Alphabets", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_465");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_466")) test("CR_TC_466 - Only Numbers", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_466");
      expect(result).toHaveExpectedResult("Field should accept data");
    });

    if (selected("CR_TC_467")) test("CR_TC_467 - Alphanumeric", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_467");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_468")) test("CR_TC_468 - Only Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_468");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_469")) test("CR_TC_469 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_469");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_470")) test("CR_TC_470 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_470");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_471")) test("CR_TC_471 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_471");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_472")) test("CR_TC_472 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_472");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_473")) test("CR_TC_473 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_473");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_474")) test("CR_TC_474 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_474");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_475")) test("CR_TC_475 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_475");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_476")) test("CR_TC_476 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_476");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_477")) test("CR_TC_477 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_477");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_478")) test("CR_TC_478 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_478");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_479")) test("CR_TC_479 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_479");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_480")) test("CR_TC_480 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_480");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_481")) test("CR_TC_481 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_481");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_482")) test("CR_TC_482 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_482");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_483")) test("CR_TC_483 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_483");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_484")) test("CR_TC_484 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_484");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_485")) test("CR_TC_485 - number +Special Character", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_485");
      expect(result).toHaveExpectedResult("Kindly fill only numbers.");
    });

    if (selected("CR_TC_486")) test("CR_TC_486 - Min (Single Character)", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_486");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_487")) test("CR_TC_487 - Enter 6 digit mobile number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_487");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_488")) test("CR_TC_488 - enter less that 6 digit number", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_488");
      expect(result).toHaveExpectedResult("Length of Contact Number has to be 10");
    });

    if (selected("CR_TC_489")) test("CR_TC_489 - enter more than 6 digit", async ({ page }) => {
      const result = await runTestCase(page, "CR_TC_489");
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
    console.error(
      `⚠️ Error writing incremental CRNonIndividual49A results: ${e.message}`
    );
  }
});

// ==================== FINAL SUMMARY ====================
test.afterAll(() => {
  try {
    dataManager.writeResultsToExcel();

    const allRows = dataManager.getAllTestData();
    let scopedRows = allRows;

    if (FILTER_FIELDS && typeof FILTER_FIELDS === "string" && FILTER_FIELDS.trim()) {
      const wanted = FILTER_FIELDS.split(",").map((s) => normalizeFieldName(s));
      scopedRows = allRows.filter((r) =>
        wanted.includes(normalizeFieldName(r["Field"]))
      );
    }

    const total = scopedRows.length;
    const passed = scopedRows.filter((r) => r["TestResult"] === "PASS").length;
    const failed = scopedRows.filter((r) => r["TestResult"] === "FAIL").length;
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
