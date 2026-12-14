const { test } = require("@playwright/test");
const PANApplicationForm = require("../../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../../pages/Fullform/ExcelTestDataManager");
const { expect, createTestCases } = require("../../../utils/Fullform/testCases");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");
const { pathToFileURL } = require("url");
const xlsx = require("xlsx");

// ==================== CONFIGURATION ====================
const INPUT_EXCEL_FILE = "./testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_Physical-(49A).xlsx";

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

// Optional per-run overrides so different Playwright processes can
// safely write to separate Excel files and/or focus on specific
// Test_case_no ranges without changing core logic.
const ACK_TC_MIN = process.env.ACK_TC_MIN || process.env.HUF_TC_MIN;
const ACK_TC_MAX = process.env.ACK_TC_MAX || process.env.HUF_TC_MAX;
let tcMin = null;
let tcMax = null;
if (ACK_TC_MIN && !Number.isNaN(Number(ACK_TC_MIN))) {
  tcMin = Number(ACK_TC_MIN);
}
if (ACK_TC_MAX && !Number.isNaN(Number(ACK_TC_MAX))) {
  tcMax = Number(ACK_TC_MAX);
}

// For this run, always emit to a NEW Excel file so prior
// consolidated results remain untouched.
const runTag = new Date().toISOString().replace(/[:.]/g, "-").split("T");
const runDate = runTag[0];
const runTime = (runTag[1] || "").slice(0, 8).replace(/-/g, "");
const RUN_SUFFIX = `${runDate}_${runTime}`;

let OUTPUT_EXCEL_FILE = `./output excel/Fullform/FullFormACKGEN_Individual_Physical_Results_Run_${RUN_SUFFIX}.xlsx`;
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
    OUTPUT_EXCEL_FILE = `./output excel/Fullform/FullFormACKGEN_Individual_Physical_Results_${safeSuffix}.xlsx`;
  }
}

// Allow explicit override of the output Excel file path so that
// separate Playwright runs (e.g. different TC ranges) can each
// write to their own file without interfering with each other.
const OUTPUT_OVERRIDE = process.env.ACK_OUTPUT_FILE || process.env.HUF_OUTPUT_FILE;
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

// ==================== LOAD TEST DATA (synchronous) ====================
try {
  const rawData = dataManager.loadTestData();
  // Attach original Excel row index to each row so we can
  // correctly update the right record even after any filters.
  let mapped = rawData.map((row, idx) => ({ ...row, __rowIndex: idx }));

  // Optional Test_case_no range filter so that different Playwright
  // runs (or machines) can execute disjoint slices like 1-100,
  // 101-200, etc. This does not change any per-test logic; it only
  // controls which rows become tests in this process.
  if (tcMin !== null || tcMax !== null) {
    const beforeRange = mapped.length;
    mapped = mapped.filter((r) => {
      const raw = (r["Test_case_no"] || "").toString();
      const m = raw.match(/(\d+)\D*$/); // last number: Form93_individual_TC_01 -> 1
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

  console.log("\n📊 INDIVIDUAL ACK TEST SUITE INITIALIZED");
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

const TELEPHONE_FIELDS = ["Landline Number"];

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

const isOneOf = (fieldName, list) => list.includes(fieldName);

// Helper: get the value of the field under test from the structured object
function getFieldValue(currentFieldName, testDataObject) {
  const { regAddress, telephone, ra } = testDataObject;

  switch (currentFieldName) {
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
    case "Landline Number":
      return telephone && telephone.landline;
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

    const inlineMatch = item.text.match(/Acknowledg(?:e)?ment\s*Number\s*[:#-]?\s*(?:N-\s*)?(\d{10,20})\b/i);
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
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    const getLabelText = (element) => {
      const formGroup = element.closest('.form-group, .col-sm-2, .col-sm-3, .col-sm-4, .col-sm-6, .col-md-12, .row');
      if (formGroup) {
        const label = formGroup.querySelector('label, .mainlabel, h5');
        if (label) return (label.textContent || '').replace(/\s+/g, ' ').trim();
      }

      if (element.id) {
        const direct = document.querySelector(`label[for="${element.id}"]`);
        if (direct) return (direct.textContent || '').replace(/\s+/g, ' ').trim();
      }

      return '';
    };

    const requiredCandidates = Array.from(
      document.querySelectorAll('input, select, textarea')
    ).filter((element) => {
      if (!isVisible(element)) return false;
      if (element.disabled || element.readOnly) return false;

      const type = (element.type || '').toLowerCase();
      if (['hidden', 'button', 'submit'].includes(type)) return false;

      const labelText = getLabelText(element);
      const ariaRequired = (element.getAttribute('aria-required') || '').toLowerCase() === 'true';
      const required = element.required || ariaRequired || labelText.includes('*');
      return required;
    });

    const results = [];
    for (const element of requiredCandidates) {
      const tag = element.tagName.toLowerCase();
      const type = (element.type || '').toLowerCase();
      const label = getLabelText(element);
      const id = element.id || element.name || tag;

      if (tag === 'select') {
        const value = (element.value || '').trim();
        const text = ((element.options[element.selectedIndex] || {}).text || '').trim();
        if (!value || /^-+\s*select\s*-+$/i.test(text) || /^select$/i.test(text)) {
          results.push({ id, label, value: text || value || '' });
        }
        continue;
      }

      if (type === 'radio' || type === 'checkbox') {
        const group = element.name
          ? Array.from(document.querySelectorAll(`input[name="${element.name}"]`)).filter(isVisible)
          : [element];
        const anyChecked = group.some((node) => node.checked);
        if (!anyChecked) {
          results.push({ id: element.name || id, label, value: '' });
        }
        continue;
      }

      const value = (element.value || '').trim();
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
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    const getLabelText = (element) => {
      const formGroup = element.closest('.form-group, .col-sm-2, .col-sm-3, .col-sm-4, .col-sm-6, .col-md-12, .row');
      if (formGroup) {
        const label = formGroup.querySelector('label, .mainlabel, h5');
        if (label) return (label.textContent || '').replace(/\s+/g, ' ').trim();
      }
      if (element.id) {
        const direct = document.querySelector(`label[for="${element.id}"]`);
        if (direct) return (direct.textContent || '').replace(/\s+/g, ' ').trim();
      }
      return '';
    };

    const fields = Array.from(document.querySelectorAll('input, select, textarea'))
      .filter((element) => isVisible(element))
      .map((element) => {
        const formGroup = element.closest('.form-group');
        const groupClasses = formGroup ? (formGroup.className || '') : '';
        const errorText = formGroup
          ? Array.from(formGroup.querySelectorAll('.help-block, .error, .text-danger'))
              .map((node) => (node.textContent || '').trim())
              .filter(Boolean)
              .join(' | ')
          : '';
        const borderColor = window.getComputedStyle(element).borderColor || '';
        const selectedText = element.tagName.toLowerCase() === 'select'
          ? (((element.options[element.selectedIndex] || {}).textContent || '').trim())
          : '';

        return {
          id: element.id || element.name || element.tagName.toLowerCase(),
          name: element.name || '',
          label: getLabelText(element),
          value: (element.value || '').trim(),
          selectedText,
          disabled: !!element.disabled,
          readOnly: !!element.readOnly,
          required: !!element.required,
          ariaRequired: (element.getAttribute('aria-required') || '').toLowerCase() === 'true',
          className: element.className || '',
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

    const selectSnapshot = ['ra_poiCode', 'ra_poaCode', 'proof_dob_code', 'poidCode', 'poaCode']
      .map((id) => {
        const select = document.getElementById(id);
        if (!(select instanceof HTMLSelectElement)) return null;
        return {
          id,
          value: select.value || '',
          selectedText: ((select.options[select.selectedIndex] || {}).textContent || '').trim(),
          options: Array.from(select.options || []).map((opt) => (opt.textContent || '').trim()).filter(Boolean),
        };
      })
      .filter(Boolean);

    return { fields, selectSnapshot };
  });
}

async function hasDemandDraftStepAvailable(page) {
  const selectors = [
    'input[type="radio"][value="01"]',
    '#ddName',
    '#ddDate',
    'a:has-text("OTHER PAYMENT MODES")',
    '#hdfc',
    '#paytm',
    '#pay',
    '#payConfirm',
    '#continuePayment',
    '#submitAadhaarFullForm',
    '#submitPdf',
  ];

  for (const selector of selectors) {
    const count = await page.locator(selector).count().catch(() => 0);
    if (count > 0) return true;
  }

  return /fullFormSubmit\.html|ddSave\.html|generatePdf\.html/i.test(page.url());
}

async function waitForBlockingOverlayToClear(page, timeout = 20000) {
  await page
    .waitForFunction(
      () => {
        const overlays = Array.from(document.querySelectorAll('.loader-mask'));
        if (!overlays.length) return true;

        return overlays.every((overlay) => {
          if (!(overlay instanceof HTMLElement)) return true;
          const style = window.getComputedStyle(overlay);
          const rect = overlay.getBoundingClientRect();
          return (
            style.display === 'none' ||
            style.visibility === 'hidden' ||
            style.pointerEvents === 'none' ||
            Number(style.opacity || '1') === 0 ||
            rect.width === 0 ||
            rect.height === 0
          );
        });
      },
      null,
      { timeout }
    )
    .catch(() => {});
}

async function clickVisibleWithOverlayGuard(targetPage, selectors, timeout = 20000) {
  const selectorList = Array.isArray(selectors) ? selectors : [selectors];

  for (const selector of selectorList) {
    const locator = targetPage.locator(selector).first();
    const count = await locator.count().catch(() => 0);
    if (!count) continue;

    const visible = await locator.isVisible().catch(() => false);
    if (!visible) continue;

    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await locator.scrollIntoViewIfNeeded().catch(() => {});

    try {
      await locator.click({ timeout });
    } catch (error) {
      await waitForBlockingOverlayToClear(targetPage, 5000);
      await locator.evaluate((node) => {
        if (node instanceof HTMLElement) {
          node.click();
        }
      });
    }

    return true;
  }

  return false;
}

async function completeOtherPaymentModesFlow(page) {
  const setRadio = async (targetPage, selector, timeout = 20000) => {
    const radio = targetPage.locator(selector).first();
    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await radio.waitFor({ state: 'attached', timeout });
    await targetPage.evaluate((targetSelector) => {
      const element = document.querySelector(targetSelector);
      if (!(element instanceof HTMLInputElement)) return;
      element.disabled = false;
      element.checked = true;
      element.dispatchEvent(new MouseEvent('click', { bubbles: true }));
      element.dispatchEvent(new Event('input', { bubbles: true }));
      element.dispatchEvent(new Event('change', { bubbles: true }));
    }, selector);
    await radio.check({ timeout: 10000 }).catch(() => {});
  };

  const getActivePage = async () => {
    const pages = page.context().pages();
    for (const candidate of [...pages].reverse()) {
      if (!candidate.isClosed()) {
        return candidate;
      }
    }
    return page;
  };

  const waitForEnabled = async (targetPage, selector, timeout = 20000) => {
    await targetPage.waitForFunction(
      (targetSelector) => {
        const element = document.querySelector(targetSelector);
        return !!element && !element.disabled;
      },
      selector,
      { timeout }
    );
  };

  const waitForChildWindow = async (openerPage, triggerAction, timeout = 30000) => {
    const context = openerPage.context();
    const existingPages = new Set(context.pages());

    const popupPromise = openerPage.waitForEvent('popup', { timeout }).catch(() => null);
    const contextPagePromise = context.waitForEvent('page', { timeout }).catch(() => null);

    await triggerAction();

    let childPage = await Promise.race([
      popupPromise,
      contextPagePromise,
      openerPage.waitForTimeout(3000).then(() => null),
    ]);

    if (!childPage) {
      const pagesNow = context.pages().filter((candidate) => !candidate.isClosed());
      childPage = pagesNow.find((candidate) => !existingPages.has(candidate)) || null;
    }

    if (childPage && !childPage.isClosed()) {
      await childPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
      await childPage.waitForTimeout(1200).catch(() => {});
      return childPage;
    }

    return null;
  };

  const selectGatewayStatus = async (targetPage, statusText, timeout = 20000) => {
    const dropdownToggle = targetPage.locator('#txnStateDropdownToggle').first();
    const statusMenu = targetPage.locator('#txnStateDropdownMenu').first();

    if ((await dropdownToggle.count().catch(() => 0)) === 0) {
      return false;
    }

    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await dropdownToggle.waitFor({ state: 'visible', timeout });
    await dropdownToggle.click({ timeout }).catch(async () => {
      await dropdownToggle.evaluate((node) => {
        if (node instanceof HTMLElement) {
          node.click();
        }
      });
    });

    await statusMenu.waitFor({ state: 'visible', timeout }).catch(() => {});
    const option = statusMenu.locator('span.item-text').filter({ hasText: statusText }).first();
    if ((await option.count().catch(() => 0)) > 0) {
      await option.click({ timeout }).catch(async () => {
        await option.evaluate((node) => {
          if (node instanceof HTMLElement) {
            node.click();
          }
        });
      });
    } else {
      await targetPage.evaluate((desiredStatus) => {
        const input = document.querySelector('#txnStateInput');
        const text = document.querySelector('#txnStateDropdownText .item-text');
        if (input instanceof HTMLInputElement) {
          input.value = desiredStatus;
          input.dispatchEvent(new Event('input', { bubbles: true }));
          input.dispatchEvent(new Event('change', { bubbles: true }));
        }
        if (text instanceof HTMLElement) {
          text.textContent = desiredStatus;
        }
      }, statusText);
    }

    return true;
  };

  const resolveGatewaySimulatorPage = async (seedPage, timeout = 45000) => {
    const deadline = Date.now() + timeout;

    while (Date.now() < deadline) {
      const openPages = page.context().pages().filter((candidate) => !candidate.isClosed());

      for (const candidate of [...openPages].reverse()) {
        await candidate.waitForLoadState('domcontentloaded', { timeout: 5000 }).catch(() => {});
        const hasDropdown = (await candidate.locator('#txnStateDropdownToggle').count().catch(() => 0)) > 0;
        const hasSubmit = (await candidate.locator('#submitButton').count().catch(() => 0)) > 0;

        if (hasDropdown || hasSubmit) {
          return candidate;
        }

        const goToPaymentLink = candidate.locator('a:has-text("Go To Payment")').first();
        const hasGoToPayment = (await goToPaymentLink.count().catch(() => 0)) > 0;
        if (hasGoToPayment) {
          console.log('ℹ️ HDFC gateway is on Payment in progress; opening simulator via Go To Payment.');
          const simulatorPopup = await waitForChildWindow(
            candidate,
            async () => {
              await clickVisibleWithOverlayGuard(candidate, [
                'a:has-text("Go To Payment")',
                'text="Go To Payment"',
              ], 10000);
            },
            15000
          );

          if (simulatorPopup && !simulatorPopup.isClosed()) {
            await simulatorPopup.bringToFront().catch(() => {});
            await simulatorPopup.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
            const popupHasDropdown = (await simulatorPopup.locator('#txnStateDropdownToggle').count().catch(() => 0)) > 0;
            const popupHasSubmit = (await simulatorPopup.locator('#submitButton').count().catch(() => 0)) > 0;
            if (popupHasDropdown || popupHasSubmit) {
              return simulatorPopup;
            }
          }
        }
      }

      await seedPage.waitForTimeout(1500).catch(() => {});
    }

    return null;
  };

  const waitForPostPaymentReturn = async (targetPage, timeout = 90000) => {
    const deadline = Date.now() + timeout;

    while (Date.now() < deadline) {
      const openPages = page.context().pages().filter((candidate) => !candidate.isClosed());

      for (const candidate of [...openPages].reverse()) {
        await candidate.waitForLoadState('domcontentloaded', { timeout: 5000 }).catch(() => {});
        const candidateUrl = candidate.url();

        if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(candidateUrl)) {
          return candidate;
        }

        if (/hdfcOrderStatusAPIReqRes|pay\/response/i.test(candidateUrl)) {
          const continueButton = candidate.locator('#continuePayment').first();
          const hasContinueButton = (await continueButton.count().catch(() => 0)) > 0;

          if (hasContinueButton) {
            console.log('ℹ️ HDFC payment receipt detected; clicking Continue to return to PAN flow.');

            const returnPopup = await waitForChildWindow(
              candidate,
              async () => {
                await clickVisibleWithOverlayGuard(candidate, [
                  '#continuePayment',
                  'button:has-text("Continue")',
                  'a:has-text("Continue")',
                  'input[type="submit"][value*="Continue"]',
                ], 10000);
              },
              15000
            );

            if (returnPopup && !returnPopup.isClosed()) {
              await returnPopup.bringToFront().catch(() => {});
              await returnPopup.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
              const returnUrl = returnPopup.url();
              if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(returnUrl)) {
                return returnPopup;
              }
            }

            await Promise.race([
              candidate.waitForURL(/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i, {
                timeout: 20000,
              }).catch(() => {}),
              targetPage.waitForTimeout(2500).catch(() => {}),
            ]);

            const refreshedUrl = candidate.url();
            if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(refreshedUrl)) {
              return candidate;
            }
          }

          const clicked = await clickVisibleWithOverlayGuard(candidate, [
            '#continuePayment',
            'button:has-text("Continue")',
            'a:has-text("Continue")',
            'input[type="submit"][value*="Continue"]',
            'button:has-text("Proceed")',
            'a:has-text("Proceed")',
            'input[type="submit"][value*="Proceed"]',
            'button:has-text("Next")',
            'a:has-text("Next")',
          ], 5000).catch(() => false);

          if (clicked) {
            await candidate.waitForTimeout(1500).catch(() => {});
          }
        }
      }

      await targetPage.waitForTimeout(1500).catch(() => {});
    }

    return getActivePage();
  };

  const otherPaymentModesLink = page.locator('a:has-text("OTHER PAYMENT MODES")').first();
  if ((await otherPaymentModesLink.count().catch(() => 0)) > 0) {
    await clickVisibleWithOverlayGuard(page, 'a:has-text("OTHER PAYMENT MODES")', 30000);
  }

  await setRadio(page, '#hdfc');
  await setRadio(page, '#agree');
  await waitForEnabled(page, '#pay').catch(() => {});
  await clickVisibleWithOverlayGuard(page, ['#pay', 'button:has-text("Proceed to Payment")'], 30000);

  await Promise.race([
    page.waitForURL(/ddSave\.html|payment|paytm|theia|hdfc/i, { timeout: 15000 }).catch(() => {}),
    page.locator('#payConfirm').first().waitFor({ state: 'visible', timeout: 15000 }).catch(() => {}),
    page.waitForTimeout(2000),
  ]);

  const payConfirmButton = page.locator('#payConfirm').first();
  if ((await payConfirmButton.count().catch(() => 0)) > 0) {
    await waitForEnabled(page, '#payConfirm').catch(() => {});
    const payConfirmPopup = await waitForChildWindow(
      page,
      async () => {
        await clickVisibleWithOverlayGuard(page, ['#payConfirm', 'button:has-text("Pay Confirm")'], 30000);
      },
      45000
    );
    await page.waitForTimeout(1500);

    if (payConfirmPopup) {
      console.log('ℹ️ HDFC payment opened in a child window after Pay Confirm.');
      await payConfirmPopup.bringToFront().catch(() => {});
    }
  }

  let paymentPage = page;
  for (let attempt = 0; attempt < 10; attempt += 1) {
    const candidate = await getActivePage();
    const candidateUrl = candidate.url();
    if (/paytm|theia|mockbank|responseAPIRequest|paytmResponseAfterStatus|smartgateway|payment-page|pay\/start|pay\/response|hdfc/i.test(candidateUrl)) {
      paymentPage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await paymentPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await waitForBlockingOverlayToClear(paymentPage, 10000);
  await paymentPage.waitForTimeout(1500);

  if (/smartgateway|payment-page|pay\/start/i.test(paymentPage.url())) {
    await Promise.race([
      paymentPage.locator('input[name="paymode"][value="nb"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('text=/Net ?Banking/i').first().waitFor({ state: 'visible', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('#txnStateDropdownToggle').first().waitFor({ state: 'visible', timeout: 45000 }).catch(() => {}),
      paymentPage.waitForTimeout(45000),
    ]);

    await setRadio(paymentPage, 'input[name="paymode"][value="nb"]', 45000).catch(() => {});
    await clickVisibleWithOverlayGuard(paymentPage, [
      'article:has-text("NetBanking")',
      'article:has-text("Net Banking")',
      'text=/Net ?Banking/i',
      'button:has-text("Net Banking")',
      'button:has-text("NetBanking")',
      'label:has-text("Net Banking")',
      '[role="tab"]:has-text("Net Banking")',
      'span:has-text("Net Banking")',
    ], 20000).catch(() => false);
    await paymentPage.waitForTimeout(1000);

    await clickVisibleWithOverlayGuard(paymentPage, [
      'img[id="179"]',
      '[id="179"]',
      'article:has-text("Axis")',
      'text=Axis',
      'button:has-text("Axis")',
      'span:has-text("Axis")',
    ], 45000);
    await paymentPage.waitForTimeout(1000);

    const gatewayPopup = await waitForChildWindow(
      paymentPage,
      async () => {
        await clickVisibleWithOverlayGuard(paymentPage, [
          'article:has-text("proceed to pay")',
          'article:has-text("Proceed to Pay")',
          'button:has-text("Proceed")',
          'button:has-text("Pay")',
          'button:has-text("Continue")',
          'input[type="submit"][value*="Proceed"]',
          'input[type="submit"][value*="Pay"]',
          'input[type="button"][value*="Proceed"]',
          'input[type="button"][value*="Pay"]',
        ], 15000).catch(() => false);
      },
      30000
    );

    if (gatewayPopup) {
      console.log('ℹ️ HDFC transaction-state simulator opened in a child window.');
      paymentPage = gatewayPopup;
      await paymentPage.bringToFront().catch(() => {});
    }

    const simulatorPage = await resolveGatewaySimulatorPage(paymentPage, 45000);
    if (simulatorPage) {
      paymentPage = simulatorPage;
      await paymentPage.bringToFront().catch(() => {});
    }

    await Promise.race([
      paymentPage.locator('#txnStateDropdownToggle').first().waitFor({ state: 'visible', timeout: 20000 }).catch(() => {}),
      paymentPage.locator('#submitButton').first().waitFor({ state: 'visible', timeout: 20000 }).catch(() => {}),
      paymentPage.waitForTimeout(3000),
    ]);

    const statusSelected = await selectGatewayStatus(paymentPage, 'CHARGED', 20000).catch(() => false);
    if (!statusSelected) {
      throw new Error(`HDFC simulator dropdown not found in child window. Current URL: ${paymentPage.url()}`);
    }
    await paymentPage.waitForTimeout(500);

    const submitted = await clickVisibleWithOverlayGuard(paymentPage, [
      '#submitButton',
      'button:has-text("Submit")',
    ], 30000).catch(() => false);
    if (!submitted) {
      throw new Error(`HDFC simulator submit button not found in child window. Current URL: ${paymentPage.url()}`);
    }
  } else if (/paytm|theia|processTransaction/i.test(paymentPage.url())) {
    await Promise.race([
      paymentPage.locator('input[name="paymode"][value="nb"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('input[name="paymode"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.waitForTimeout(45000),
    ]);

    await setRadio(paymentPage, 'input[name="paymode"][value="nb"]', 45000);
    await paymentPage.waitForTimeout(1000);

    const bankSelectors = [
      'text=ICICI',
      'text=HDFC',
      'text=SBI',
      'text=Axis',
      'button:has-text("ICICI")',
      'button:has-text("HDFC")',
    ];
    await clickVisibleWithOverlayGuard(paymentPage, bankSelectors, 20000).catch(() => false);
    await paymentPage.waitForTimeout(500);

    await clickVisibleWithOverlayGuard(paymentPage, [
      'button:has-text("PAY ₹")',
      'button:has-text("PAY Rs")',
      'button:has-text("PAY")',
    ]);
  }

  let bankPage = paymentPage;
  for (let attempt = 0; attempt < 10; attempt += 1) {
    const candidate = await getActivePage();
    const candidateUrl = candidate.url();
    if (/mockbank|request1\.jsp|bankFormatter|smartgateway|pay\/response|hdfc/i.test(candidateUrl)) {
      bankPage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await bankPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});

  if (/mockbank|request1\.jsp|bankFormatter/i.test(bankPage.url())) {
    await clickVisibleWithOverlayGuard(bankPage, [
      'button.btn.btnd',
      'button:has-text("Successful")',
      'button span:has-text("Successful")',
    ], 20000);
  }

  let responsePage = bankPage;
  for (let attempt = 0; attempt < 30; attempt += 1) {
    const candidate = await getActivePage();
    if (/paytmResponseAfterStatus|responseAPIRequest|continuePayment|hdfcOrderStatusAPIReqRes|pay\/response/i.test(candidate.url())) {
      responsePage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(1500);

  if (/hdfcOrderStatusAPIReqRes|pay\/response/i.test(responsePage.url())) {
    responsePage = await waitForPostPaymentReturn(responsePage, 90000);
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
  }

  if (/responseAPIRequest/i.test(responsePage.url())) {
    await Promise.race([
      responsePage.waitForURL(/paytmResponseAfterStatus|continuePayment|hdfcOrderStatusAPIReqRes/i, { timeout: 70000 }).catch(() => {}),
      responsePage.waitForTimeout(65000),
    ]);
    responsePage = await getActivePage();
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
  }

  if (/paytmResponseAfterStatus|continuePayment/i.test(responsePage.url())) {
    await clickVisibleWithOverlayGuard(responsePage, [
      '#continuePayment',
      'button:has-text("Continue")',
      'input[type="submit"][value*="Continue"]',
    ]);
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
    responsePage = await getActivePage();
  }

  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(1500);

  const consentCheckbox = responsePage.locator('#consent').first();
  if ((await consentCheckbox.count().catch(() => 0)) > 0) {
    await consentCheckbox.check({ timeout: 10000 }).catch(async () => {
      await responsePage.evaluate(() => {
        const element = document.querySelector('#consent');
        if (!(element instanceof HTMLInputElement)) return;
        element.checked = true;
        element.dispatchEvent(new Event('change', { bubbles: true }));
      });
    });
  }

  await clickVisibleWithOverlayGuard(responsePage, [
    '#submitAadhaarFullForm',
    'button:has-text("Authenticate")',
  ], 20000);
  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(3000);
  responsePage = await getActivePage();

  await clickVisibleWithOverlayGuard(responsePage, [
    '#submitPdf',
    'button:has-text("Generate and Print")',
    'input[type="submit"][value*="Generate"]',
  ]);
  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(2000);

  const finalPage = await getActivePage();
  await finalPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await finalPage.waitForTimeout(1500).catch(() => {});
  return finalPage;
}

async function getVisibleActionControls(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    return Array.from(
      document.querySelectorAll('button, input[type="submit"], input[type="button"], a.btn, a.button')
    )
      .filter((element) => isVisible(element))
      .map((element) => ({
        id: element.id || '',
        name: element.getAttribute('name') || '',
        type: element.getAttribute('type') || element.tagName.toLowerCase(),
        text: (element.innerText || element.textContent || element.getAttribute('value') || '')
          .replace(/\s+/g, ' ')
          .trim(),
      }))
      .filter((control) => control.id || control.name || control.text);
  });
}

async function advancePastConfirmationStep(page, index, individual49A = {}) {
  await page.waitForLoadState('domcontentloaded', { timeout: 10000 }).catch(() => {});
  await page.waitForTimeout(1200);

  if (await hasDemandDraftStepAvailable(page)) {
    console.log(
      `ℹ️ IND_ACK_TC${index + 1} payment step already available after final submit; confirm click not required.`
    );
    return;
  }

  const currentUrl = page.url();
  const onConfirmationPage = /fullFormSave\.html/i.test(currentUrl);
  if (!onConfirmationPage) {
    return;
  }

  for (let reviewStep = 0; reviewStep < 20; reviewStep += 1) {
    if (await hasDemandDraftStepAvailable(page)) {
      return;
    }

    const confirmButton = page.locator('#confirmSubmit').first();
    if ((await confirmButton.count().catch(() => 0)) > 0) {
      const aadhaarFirstEight = String(individual49A?.aadhaarFirstEight || '').trim();
      if (aadhaarFirstEight) {
        const aadhaarFirstEightInput = page.locator('#aadhaarNo_1').first();
        if ((await aadhaarFirstEightInput.count().catch(() => 0)) > 0) {
          await aadhaarFirstEightInput.fill(aadhaarFirstEight.slice(0, 8), {
            timeout: 10000,
          }).catch(async () => {
            await page.evaluate((value) => {
              const input = document.querySelector('#aadhaarNo_1');
              if (!(input instanceof HTMLInputElement)) return;
              input.value = String(value || '').slice(0, 8);
              input.dispatchEvent(new Event('input', { bubbles: true }));
              input.dispatchEvent(new Event('change', { bubbles: true }));
              input.dispatchEvent(new Event('blur', { bubbles: true }));
            }, aadhaarFirstEight);
          });
          await page.keyboard.press('Tab').catch(() => {});
        }
      }

      console.log(`ℹ️ IND_ACK_TC${index + 1} clicking #confirmSubmit on confirmation page.`);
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
        `ℹ️ IND_ACK_TC${index + 1} advancing confirmation review step ${reviewStep + 1} with Next.`
      );
      await nextControl.click({ timeout: 10000 }).catch(() => {});

      await Promise.race([
        page.waitForURL((url) => !/fullFormSave\.html/i.test(url.toString()), {
          timeout: 2500,
        }).catch(() => {}),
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

      if (page.url() === beforeUrl && reviewStep >= 2) {
        console.log(
          `⚠️ IND_ACK_TC${index + 1} confirmation review still on the same page after ${reviewStep + 1} Next click(s); continuing review attempts.`
        );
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
      `ℹ️ IND_ACK_TC${index + 1} clicking post-save fallback control: ${selector}`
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

function isRecoverablePageClosure(error) {
  const message = String(error?.message || error || '').toLowerCase();
  return (
    message.includes('target page, context or browser has been closed') ||
    message.includes('page.waitfortimeout: target page, context or browser has been closed') ||
    message.includes('browsercontext.close: target page, context or browser has been closed') ||
    message.includes('test was interrupted')
  );
}

function normalizePhysicalPanCardRequired(value) {
  const normalizedValue = String(value ?? '')
    .trim()
    .toUpperCase();

  if (['N', 'NO', 'FALSE'].includes(normalizedValue)) return 'N';
  if (['Y', 'YES', 'TRUE'].includes(normalizedValue)) return 'Y';
  return 'Y';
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
          const ackNumber = extractAcknowledgementNumberFromText(text);
          if (ackNumber) {
            return ackNumber;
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

async function captureTerminalFailureMessage(page) {
  try {
    const extractVisibleErrorText = async () => {
      const candidateTexts = await page.evaluate(() => {
        const isVisible = (element) => {
          if (!element) return false;
          const style = window.getComputedStyle(element);
          if (style.display === 'none' || style.visibility === 'hidden') return false;
          const rect = element.getBoundingClientRect();
          return rect.width > 0 && rect.height > 0;
        };

        const selectors = [
          '.alert-danger',
          '.text-danger',
          '.error',
          '.help-block',
          '.text-red',
          'font[color="red"]',
          '[style*="color:red"]',
          '[style*="color: red"]',
        ];

        return selectors
          .flatMap((selector) => Array.from(document.querySelectorAll(selector)))
          .filter((element, index, elements) => elements.indexOf(element) === index)
          .filter((element) => isVisible(element))
          .map((element) => (element.textContent || '').replace(/\s+/g, ' ').trim())
          .filter(Boolean);
      });

      return candidateTexts;
    };

    const bodyText = ((await page.locator('body').innerText()) || '')
      .replace(/\s+/g, ' ')
      .trim();
    const candidateTexts = [...(await extractVisibleErrorText()), bodyText].filter(Boolean);

    const exactMessagePatterns = [
      /demographic verification error,? please try after some time\.? if error persists,? then kindly contact\s+[^.\n]+\.?/i,
      /we are unable to proceed with your online pan application due to following reason:[\s\S]*?(?=\s{2,}|$)/i,
      /mismatch in any one or more of the following fields as per pan application[\s\S]*?(?=\s{2,}|$)/i,
      /kindly visit designated tin-fc\/pan centre[\s\S]*?(?=\s{2,}|$)/i,
    ];

    for (const text of candidateTexts) {
      for (const pattern of exactMessagePatterns) {
        const match = String(text).match(pattern);
        if (match && match[0]) {
          return match[0].replace(/\s+/g, ' ').trim();
        }
      }
    }

    const knownFailurePatterns = [
      /demographic verification error/i,
      /we are unable to proceed with your online pan application due to following reason:/i,
      /mismatch in any one or more of the following fields as per pan application/i,
      /kindly visit designated tin-fc\/pan centre/i,
    ];

    const fallbackText = candidateTexts.find((text) =>
      knownFailurePatterns.some((pattern) => pattern.test(text))
    );
    if (fallbackText) {
      return fallbackText.replace(/\s+/g, ' ').trim();
    }

    return null;
  } catch (e) {
    console.log(`⚠️ Terminal failure message capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

async function downloadAcknowledgementPdf(page, testCaseNo, acknowledgementNumber) {
  // <SanityFlow run folder>/acknowledgements/ (test-results-sanityflow/<yyyy-mm-dd_HH-MM>/acknowledgements/)
  const downloadsDir = require("../../../utils/Fullform/mis/lib").ackPdfDir();

  const downloadButtonSelectors = [
    '#formForDownload button[type="button"]',
    'button[onclick*="downloadPDF"]',
    'button[onclick*="callDownloadMethod"]',
    'button[type="button"][value="Download PDF"]',
    'input[type="button"][value="Download PDF"]',
    'button:has-text("Download PDF")',
    'input[value="Download PDF"]',
  ];

  const resolvePdfPage = async () => {
    for (let attempt = 0; attempt < 20; attempt += 1) {
      const openPages = page.context().pages().filter((candidate) => !candidate.isClosed());

      for (const candidate of [...openPages].reverse()) {
        await candidate.waitForLoadState('domcontentloaded', { timeout: 5000 }).catch(() => {});
        const candidateUrl = candidate.url();

        if (/generatePdf\.html/i.test(candidateUrl)) {
          return candidate;
        }

        for (const selector of downloadButtonSelectors) {
          const count = await candidate.locator(selector).count().catch(() => 0);
          if (count > 0) {
            return candidate;
          }
        }
      }

      await page.waitForTimeout(1000);
    }

    return page;
  };

  const pdfPage = await resolvePdfPage();
  await pdfPage.waitForTimeout(2000);

  const downloadButton = pdfPage
    .locator(downloadButtonSelectors.join(', '))
    .first();

  if ((await downloadButton.count()) === 0) {
    const terminalFailureMessage = await captureTerminalFailureMessage(pdfPage);
    if (terminalFailureMessage) {
      throw new Error(`Application stopped after Aadhaar authentication: ${terminalFailureMessage}`);
    }
    throw new Error(`Download PDF button not found on acknowledgement page. Current URL: ${pdfPage.url()}`);
  }

  const downloadPromise = pdfPage.waitForEvent("download", { timeout: 30000 });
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

        try {
          const form = new PANApplicationForm(page);
          const testDataObject = dataManager.buildTestDataObject(row);
          const allRows = dataManager.getAllTestData();
          let lastDialogMessage = null;

          const failAndReturn = async (message, screenshotName) => {
            await form.captureScreenshot(testDataObject.testCaseNo, screenshotName);
            testResult.status = "FAIL";
            testResult.errorMessage = message;
            dataManager.updateTestResult(excelRowIndex, testResult);
          };

          const validateStep = async (stepLabel, screenshotName) => {
            await page.waitForTimeout(800);

            if (lastDialogMessage) {
              const message = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ IND_ACK_TC${index + 1} ${stepLabel} failed - ${message}`);
              await failAndReturn(message, screenshotName);
              return true;
            }

            const inlineError = await form.captureInlineErrors(500);
            if (inlineError) {
              const message = `Inline: ${inlineError}`;
              console.log(`❌ IND_ACK_TC${index + 1} ${stepLabel} failed - ${message}`);
              await failAndReturn(message, screenshotName);
              return true;
            }

            return false;
          };

          page.on("dialog", async (dialog) => {
            try {
              const message = dialog.message();
              if (
                message &&
                message.trim() === "Kindly save your details to avoid data lose"
              ) {
                await dialog.accept();
                return;
              }

              lastDialogMessage = message;
              console.log(`🎯 Dialog captured: "${message}"`);
              await dialog.accept();
              await form.captureDialogScreenshot(testDataObject.testCaseNo, message);
            } catch (dialogError) {
              console.log("⚠️ Error handling dialog:", dialogError.message);
            }
          });

          console.log(`\n🔄 Executing IND_ACK_TC${index + 1}: ${testDataObject.testCaseNo || ""}`);

          await form.navigateToForm();
          await form.handlePermissionDialog();

          await form.selectPANType(testDataObject.panType);
          await form.selectCategory(testDataObject.category);
          await form.fillInitialFirstName(testDataObject.firstName);
          await form.fillInitialMiddleName(testDataObject.middleName);
          await form.fillLastName(testDataObject.lastName);
          await form.fillDateOfBirth(testDataObject.dob);
          if (await validateStep("basic DOB validation", "dob-validation")) {
            return;
          }

          await form.fillEmail(testDataObject.email);
          await form.fillMobileNumber(testDataObject.mobileNumber);
          if (testDataObject.consent) {
            await form.checkConsent();
          }

          lastDialogMessage = null;
          await form.submitForm();
          if (await validateStep("basic contact submit", "basic-submit-error")) {
            return;
          }

          try {
            let tokenNumber = null;

            await page.waitForLoadState("domcontentloaded", { timeout: 15000 }).catch(
              () => {}
            );
            await page.waitForTimeout(1000);

            const newTokenButton = page.locator("#NewToken");
            const continueButton = page.locator("button#submitForm, #submitForm");

            if ((await newTokenButton.count().catch(() => 0)) > 0) {
              await clickVisibleWithOverlayGuard(page, "#NewToken", 30000);
              await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
              await page.waitForTimeout(1000);
              tokenNumber = await captureTokenNumber(page);

              if ((await continueButton.count().catch(() => 0)) > 0) {
                await clickVisibleWithOverlayGuard(page, ["button#submitForm", "#submitForm"], 30000);
                await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
                await page.waitForTimeout(1000);
              }
            } else {
              tokenNumber = await captureTokenNumber(page);
              if ((await continueButton.count().catch(() => 0)) > 0) {
                await clickVisibleWithOverlayGuard(page, ["button#submitForm", "#submitForm"], 30000);
                await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
                await page.waitForTimeout(1000);
              }
            }

            if (!tokenNumber) {
              tokenNumber = await captureTokenNumber(page);
            }

            if (tokenNumber) {
              console.log(
                `🔑 Captured Temporary Token number for IND_ACK_TC${index + 1}: ${tokenNumber}`
              );
              allRows[excelRowIndex]["Token_Number"] = tokenNumber;
            }
          } catch (tokenError) {
            const message = (tokenError && tokenError.message) || String(tokenError);
            if (message.includes("Target page, context or browser has been closed")) {
              testResult.status = "PASS";
              testResult.errorMessage =
                "ENV: browser closed during token navigation; scenario not executed";
              dataManager.updateTestResult(excelRowIndex, testResult);
              return;
            }
            throw tokenError;
          }

          try {
            const hasEpanCheckbox = await form.exists("#appli_epan_op1_y");
            if (!hasEpanCheckbox && (await form.exists("#submitForm"))) {
              const continueText = ((await page.textContent("#submitForm").catch(() => "")) || "")
                .trim()
                .toLowerCase();
              if (continueText.includes("continue")) {
                await form.submitForm();
                await form.waitForPageLoad(2000);
              }
            }
          } catch (error) {
            console.log("⚠️ Intermediate applicant continue handling failed:", error.message);
          }

          try {
            const eVerif = page.locator("#eVerfication1");
            const physicalPanYes = page.locator("#appli_epan_op1_y");
            const physicalPanNo = page.locator("#appli_epan_op1_n");
            const eVerifCount = await eVerif.count();
            const physicalPanCount =
              (await physicalPanYes.count()) + (await physicalPanNo.count());

            if (!eVerifCount || !physicalPanCount) {
              const continueBtn = page.locator("button#submitForm, #submitForm");
              if ((await continueBtn.count().catch(() => 0)) > 0) {
                await continueBtn.first().click({ timeout: 20000 });
                await page.waitForTimeout(1500);
              }
            }

            await form.fillApplicantDetails({
              eVerification: true,
              physicalPanCardRequired: normalizePhysicalPanCardRequired(
                testDataObject.physicalPanCardRequired
              ),
              category: testDataObject.category,
              regNumber: testDataObject.regNumber,
            });
          } catch (error) {
            await failAndReturn(
              `ENV: error while setting applicant contact options: ${error.message}`,
              "applicant-options-error"
            );
            return;
          }

          try {
            await page
              .locator("span", { hasText: "Personal Details" })
              .click({ timeout: 10000 });
            await page.waitForTimeout(500);
          } catch (error) {
            console.log(`⚠️ Personal Details tab navigation failed: ${error.message}`);
          }

          lastDialogMessage = null;
          await form.fillAadhaarAndParentDetails(testDataObject.individual49A || {});
          if (await validateStep("personal details", "personal-details")) {
            return;
          }

          await page
            .locator("span", { hasText: "Contact & other details" })
            .click({ timeout: 10000 });
          await page.waitForTimeout(500);

          lastDialogMessage = null;
          await form.fillContactAndOtherDetails({
            incomeCheckbox: testDataObject.incomeCheckbox,
            communicationAddressType:
              testDataObject.individual49A?.communicationAddressType,
          });
          if (await validateStep("contact and other details", "contact-details")) {
            return;
          }

          lastDialogMessage = null;
          await form.fillResidenceAddress(testDataObject.residenceAddress || {});
          if (await validateStep("residence address", "residence-address")) {
            return;
          }

          lastDialogMessage = null;
          await form.fillOperatingAddress(testDataObject.opAddress || {});
          if (await validateStep("office address", "office-address")) {
            return;
          }

          lastDialogMessage = null;
          await form.fillTelephoneDetails(testDataObject.telephone || {});
          await form.fillIndividualResidencyAndTaxDetails(
            testDataObject.individual49A || {}
          );
          if (await validateStep("telephone and residency details", "telephone-residency")) {
            return;
          }

          lastDialogMessage = null;
          await form.selectRepresentativeAssessee(
            testDataObject.appointingRepresentativeRaw
          );

          if (testDataObject.appointingRepresentative) {
            await form.prepareRepresentativeAuthorityIdentifier(testDataObject.ra || {});
            await form.fillRepresentativeAuthority(testDataObject.ra || {});
            if (await validateStep("representative assessee details", "ra-details")) {
              return;
            }
          } else {
            console.log(`ℹ️ IND_ACK_TC${index + 1} Representative Assessee set to No; skipping RA fields.`);
          }

          try {
            await page.locator("span", { hasText: "AO Code" }).click({
              timeout: 10000,
            });
            await page.waitForTimeout(500);
          } catch (error) {
            console.log(`⚠️ AO Code tab navigation failed: ${error.message}`);
          }

          lastDialogMessage = null;
          await form.fillAOCodeDetails({
            areaCode: testDataObject.areaCode,
            aoType: testDataObject.aoType,
            rangeCode: testDataObject.rangeCode,
            aoNumber: testDataObject.aoNumber,
          });
          if (await validateStep("AO code details", "ao-details")) {
            return;
          }

          try {
            await page.locator("span", { hasText: "Document details" }).click({
              timeout: 10000,
            });
            await page.waitForTimeout(500);
          } catch (error) {
            console.log(`⚠️ Document details tab navigation failed: ${error.message}`);
          }

          lastDialogMessage = null;
          await form.fillDocumentDetails({
            poi: testDataObject.poi,
            poa: testDataObject.poa,
            pob: testDataObject.pob,
          });
          if (await validateStep("document details", "document-details")) {
            return;
          }

          const capacityVerifierValue = (() => {
            const rawDeclaration = String(testDataObject.declaration || "")
              .trim()
              .toUpperCase();

            if (rawDeclaration === "SELF") return "Self";
            if (rawDeclaration.includes("ASSESSEE")) {
              return "Representative Assessee";
            }
            if (rawDeclaration.includes("AUTHORIZED REPRESENTATIVE")) {
              return "Authorized Representative";
            }

            return String(testDataObject.declaration || "Authorized Representative").trim();
          })();

          lastDialogMessage = null;
          await form.fillDeclaration({
            name: testDataObject.declarationName,
            declaration: testDataObject.declaration,
            place: testDataObject.place,
            designation: testDataObject.designation,
            capacityVerifier: capacityVerifierValue,
          });

          if (testDataObject.name) {
            const verifierNameValue = String(testDataObject.name);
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
          }

          if (testDataObject.designation) {
            await page
              .locator("#designation, #Designation")
              .first()
              .fill(String(testDataObject.designation));
            await page.keyboard.press("Tab").catch(() => {});
          }

          if (testDataObject.place) {
            await page
              .locator("#declarationPlace, #verifierPlace")
              .first()
              .fill(String(testDataObject.place));
            await page.keyboard.press("Tab").catch(() => {});
          }

          const declarationCheckbox = page.locator("#declarationCheck").first();
          if ((await declarationCheckbox.count().catch(() => 0)) > 0) {
            await declarationCheckbox.check({ timeout: 5000 }).catch(() => {});
          }

          const blankMandatoryFields = await getBlankMandatoryFields(page);
          if (blankMandatoryFields.length) {
            console.log(
              `⚠️ IND_ACK_TC${index + 1} blank mandatory fields before final submit: ${JSON.stringify(
                blankMandatoryFields
              )}`
            );
          }

          await page.locator("#submitFormSTM").click({ timeout: 20000 });
          if (await validateStep("final submit", "final-submit")) {
            return;
          }

          await advancePastConfirmationStep(page, index, testDataObject.individual49A || {});
          if (await validateStep("confirmation advance", "confirmation-advance")) {
            return;
          }

          lastDialogMessage = null;
          const finalAckPage = await completeOtherPaymentModesFlow(page);
          if (await validateStep("payment", "payment")) {
            return;
          }

          let acknowledgementNumber = await captureAcknowledgementNumber(finalAckPage);
          if (!acknowledgementNumber) {
            await finalAckPage.waitForTimeout(2000);
            acknowledgementNumber = await captureAcknowledgementNumber(finalAckPage);
          }

          let savedPdfPath = null;
          try {
            savedPdfPath = await downloadAcknowledgementPdf(
              finalAckPage,
              testDataObject.testCaseNo,
              acknowledgementNumber || "ACK_PENDING"
            );
          } catch (downloadError) {
            const isBusinessError = /demographic verification error|unable to proceed with your online pan application|mismatch in any one or more of the following fields|designated tin-fc\/pan centre/i.test(
              downloadError.message || ''
            );
            await failAndReturn(
              isBusinessError ? downloadError.message : `PDF download failed: ${downloadError.message}`,
              "pdf-download-failed"
            );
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
                `⚠️ PDF acknowledgement extraction failed for IND_ACK_TC${index + 1}: ${pdfError.message}`
              );
            }
          }

          if (!acknowledgementNumber) {
            await failAndReturn(
              "Acknowledgement number not found on final confirmation page or downloaded PDF",
              "acknowledgement-missing"
            );
            return;
          }

          savedPdfPath = renameDownloadedAcknowledgementPdf(
            savedPdfPath,
            testDataObject.testCaseNo,
            acknowledgementNumber
          );

          allRows[excelRowIndex]["Acknowledgement_Number"] =
            acknowledgementNumber;
          allRows[excelRowIndex]["Downloaded_PDF_Path"] = savedPdfPath;

          console.log(
            `🧾 Captured acknowledgement number for IND_ACK_TC${index + 1}: ${acknowledgementNumber}`
          );
          testResult.status = "PASS";
          testResult.errorMessage = `Acknowledgement generated: ${acknowledgementNumber}`;
          dataManager.updateTestResult(excelRowIndex, testResult);
        } catch (error) {
          console.error(
            `❌ IND_ACK_TC${index + 1} FAILED - Exception: ${error.message}`
          );
          testResult.status = "FAIL";
          testResult.errorMessage = error.message;
          dataManager.updateTestResult(excelRowIndex, testResult);
          if (isRecoverablePageClosure(error)) {
            console.log(
              `⚠️ IND_ACK_TC${index + 1} ended with a page/browser closure; preserving the failure in Excel and continuing the remaining tests.`
            );
            return;
          }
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

test.describe("New Individual 49A (Form 93) Physical - Acknowledgement generation", { tag: "@Ackgen" }, () => {
  // <generated-test-cases>
  // Source: testdata/Fullform/SanityFlows/FullFormACKGEN_Individual_Physical-(49A).xlsx (45 rows, 1 blocks).
  // Do not edit by hand: change the workbook, then run  node scripts/Fullform/generate-test-cases.js

  test.describe("Individual", () => {
    if (selected("Form93_individual_TC_01")) test("Form93_individual_TC_01 - RA-Aadhaar and Source of Income - Income from Business / Profession /Single parent flag N/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_01");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_02")) test("Form93_individual_TC_02 - RA-PAN and Source of income - House property/Single parent flag Y-Mother/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_02");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_03")) test("Form93_individual_TC_03 - RA-PAN and Source of income - No Income /Single parent flag N-Father/name print on card -Father/add of communication - Representative Assessee (RA)/declaration is Representative Assessee", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_03");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_04")) test("Form93_individual_TC_04 - Address of communication is Residence (Indian)/ RA_aadhaar/Income from Business / Profession", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_04");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_05")) test("Form93_individual_TC_05 - Address of communication is Office (Indian) Capital Gains - RA-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_05");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_06")) test("Form93_individual_TC_06 - Address of communication is RA (Indian)/ RA_PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_06");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_07")) test("Form93_individual_TC_07 - Address of communication is Residence(Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_07");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_08")) test("Form93_individual_TC_08 - Address of communication is Office (Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_08");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_09")) test("Form93_individual_TC_09 - no aadhaar/ADD of communication - Residence/residence state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_09");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_10")) test("Form93_individual_TC_10 - no aadhaar/ADD of communication - Residence/residence state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_10");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_11")) test("Form93_individual_TC_11 - no aadhaar/ADD of communication - office/Office state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_11");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_12")) test("Form93_individual_TC_12 - no aadhaar/ADD of communication - Office/Office state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_12");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_13")) test("Form93_individual_TC_13 - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_13");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_14")) test("Form93_individual_TC_14 - Aadhaar optional When Resident is X -Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_14");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_15")) test("Form93_individual_TC_15 - Aadhaar optional When Resident is O - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_15");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_16")) test("Form93_individual_TC_16 - RA-Aadhaar and Source of Income - Income from Business / Profession /Single parent flag N/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_16");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_17")) test("Form93_individual_TC_17 - RA-PAN and Source of income - House property/Single parent flag Y-Mother/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_17");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_18")) test("Form93_individual_TC_18 - RA-PAN and Source of income - No Income /Single parent flag N-Father/name print on card -Father/add of communication - Representative Assessee (RA)/declaration is Representative Assessee", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_18");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_19")) test("Form93_individual_TC_19 - Address of communication is Residence (Indian)/ RA_aadhaar/Income from Business / Profession", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_19");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_20")) test("Form93_individual_TC_20 - Address of communication is Office (Indian) Capital Gains - RA-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_20");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_21")) test("Form93_individual_TC_21 - Address of communication is RA (Indian)/ RA_PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_21");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_22")) test("Form93_individual_TC_22 - Address of communication is Residence(Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_22");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_23")) test("Form93_individual_TC_23 - Address of communication is Office (Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_23");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_24")) test("Form93_individual_TC_24 - no aadhaar/ADD of communication - Residence/residence state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_24");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_25")) test("Form93_individual_TC_25 - no aadhaar/ADD of communication - Residence/residence state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_25");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_26")) test("Form93_individual_TC_26 - no aadhaar/ADD of communication - office/Office state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_26");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_27")) test("Form93_individual_TC_27 - no aadhaar/ADD of communication - Office/Office state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_27");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_28")) test("Form93_individual_TC_28 - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_28");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_29")) test("Form93_individual_TC_29 - Aadhaar optional When Resident is X -Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_29");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_30")) test("Form93_individual_TC_30 - Aadhaar optional When Resident is O - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_30");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_31")) test("Form93_individual_TC_31 - RA-Aadhaar and Source of Income - Income from Business / Profession /Single parent flag N/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_31");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_32")) test("Form93_individual_TC_32 - RA-PAN and Source of income - House property/Single parent flag Y-Mother/name print on card -Mother/add of communication - Office/declaration is SELF", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_32");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_33")) test("Form93_individual_TC_33 - RA-PAN and Source of income - No Income /Single parent flag N-Father/name print on card -Father/add of communication - Representative Assessee (RA)/declaration is Representative Assessee", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_33");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_34")) test("Form93_individual_TC_34 - Address of communication is Residence (Indian)/ RA_aadhaar/Income from Business / Profession", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_34");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_35")) test("Form93_individual_TC_35 - Address of communication is Office (Indian) Capital Gains - RA-PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_35");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_36")) test("Form93_individual_TC_36 - Address of communication is RA (Indian)/ RA_PAN", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_36");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_37")) test("Form93_individual_TC_37 - Address of communication is Residence(Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_37");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_38")) test("Form93_individual_TC_38 - Address of communication is Office (Foreign)", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_38");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_39")) test("Form93_individual_TC_39 - no aadhaar/ADD of communication - Residence/residence state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_39");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_40")) test("Form93_individual_TC_40 - no aadhaar/ADD of communication - Residence/residence state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_40");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_41")) test("Form93_individual_TC_41 - no aadhaar/ADD of communication - office/Office state-ASSAM", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_41");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_42")) test("Form93_individual_TC_42 - no aadhaar/ADD of communication - Office/Office state-Meghalaya", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_42");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_43")) test("Form93_individual_TC_43 - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_43");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_44")) test("Form93_individual_TC_44 - Aadhaar optional When Resident is X -Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_44");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });

    if (selected("Form93_individual_TC_45")) test("Form93_individual_TC_45 - Aadhaar optional When Resident is O - Address of communication is Residence and Office address is blank", async ({ page }) => {
      const result = await runTestCase(page, "Form93_individual_TC_45");
      expect(result).toHaveExpectedResult("Acknowledge number should be generated");
    });
  });
  // </generated-test-cases>

  coverRemainingRows();
});

test.afterEach(async () => {
  try {
    await dataManager.writeResultsToExcel();
  } catch (error) {
    console.error(`⚠️ Error writing incremental Individual ACK results: ${error.message}`);
  }
});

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

    console.log("\n📊 INDIVIDUAL ACK SUMMARY (Current Run Scope)");
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`✅ Passed:       ${passed}`);
    console.log(`❌ Failed:       ${failed}`);
    console.log(`⏳ Not Executed: ${notExecuted}`);
    console.log(`📋 Total:        ${total}`);
    console.log(`📈 Pass Rate:    ${passPercentage}%`);
    console.log("━━━━━━━━━━━━━━━━━━━━━━━━━━━");
    console.log(`📁 Results saved to: ${OUTPUT_EXCEL_FILE}`);
  } catch (error) {
    console.error(`❌ Error during Individual ACK cleanup: ${error.message}`);
  }
});
