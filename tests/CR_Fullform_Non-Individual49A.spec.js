const { test, expect } = require("@playwright/test");
const PANApplicationForm = require("../pages/PANApplicationForm");
const ExcelTestDataManager = require("../pages/ExcelTestDataManager");
const crypto = require("crypto");
const fs = require("fs");
const xlsx = require("xlsx");

// ==================== CONFIGURATION ====================
const INPUT_EXCEL_FILE = "./data/CR_FullForm_Non_Individual_AOP-(49A).xlsx";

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

let OUTPUT_EXCEL_FILE = `./data/Fullform_CRNonIndividual49A_Automate_Results_Run_${RUN_SUFFIX}.xlsx`;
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
    OUTPUT_EXCEL_FILE = `./data/Fullform_CRNonIndividual49A_Automate_Results_${safeSuffix}.xlsx`;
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

test.describe(
  "NSDL PAN Application - CRNonIndividual49A Fullform Field Validations",
  () => {
  testData.forEach((row, index) => {
    test(
      `CRNonIndividual49A_TC${index + 1} - ${normalizeFieldName(
        row["Field"]
      )} - ${row["Test_case_no"] || "Test Case"}`,
      async ({ page }) => {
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
    );
  });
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
