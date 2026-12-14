// Form 93 (49A Individual) flow for the two paperless submission modes:
//   EKYC   "Aadhaar-based Online PAN Application"                              radio #eVerfication4 (K)
//   ESIGN  "PAN Application with supporting documents (Scan, Upload and eSign)" radio #eVerfication3 (E)
//
// The flow runs from the first page up to the Aadhaar OTP page and stops there (it never presses a "Send OTP" button).
// The steps after the OTP are still to be built: they need the VT environment, where the OTP is bypassed.
//
// Used by tests/SanityFlows/AckGen-Fullform49AIndividualEKYC.spec.js and ...ESign.spec.js.
// The form rules below come from the portal's own script (SCRIPT/STMValidationScript_min.js, read on 2026-12-13):
//   - Choosing a mode clears the address and the proofs, so the mode is chosen before anything else is filled.
//   - e-KYC: residence address, communication address, proofs (= Aadhaar), RA (= No) and "Name as per Aadhaar" are set
//     and locked by the form. The photo consent must be Yes. The PIN code as per Aadhaar is asked unless income is Salary.
//   - e-Sign: Aadhaar last 4 digits and "Name as per Aadhaar" are mandatory; photo, signature and documents are uploaded.
//   - Every "Upload" button first saves the form, then reloads the page.
//   - Salary / Business income needs the office name and address; "No income" needs them blank.
const fs = require("fs");
const path = require("path");
const PANApplicationForm = require("../../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../../pages/Fullform/ExcelTestDataManager");
const { STORES, otpPageDir } = require("../mis/lib");
const {
  captureTokenNumber,
  getBlankMandatoryFields,
  clickVisibleWithOverlayGuard,
  payThroughTestGateway,
  getVisibleActionControls,
  advancePastConfirmationStep,
  isRecoverablePageClosure,
  normalizePhysicalPanCardRequired,
  captureTerminalFailureMessage,
} = require("./steps");

const PROJECT = path.join(__dirname, "..", "..", "..");
const UPLOAD_DIR = path.join(PROJECT, "testdata", "Fullform", "Upload-files");

const MODES = {
  EKYC: { label: "e-KYC", radio: "#eVerfication4" },
  ESIGN: { label: "e-Sign", radio: "#eVerfication3" },
};

// Columns that only the e-KYC / e-Sign workbooks have
const COL = {
  photoConsent: "I agree to print my Aadhaar photo on the PAN Card",
  aadhaarPin: "PIN code as per Aadhaar",
  vendor: "e-Sign vendor",
  officeName: "Office name",
  photo: "Photo file",
  signature: "Signature file",
  documents: "Supporting document file(s)",
};

const text = (v) => String(v ?? "").trim();
const isSalary = (income) => /^salary$/i.test(text(income));

/** A result the form itself gave (dialog / inline error), or a step that could not be done: ends the test case. */
class StopCase extends Error {
  constructor(message, screenshot) {
    super(message);
    this.screenshot = screenshot;
  }
}

// ==================== FORM STEPS ====================
async function openTab(page, title) {
  await page.locator("span", { hasText: title }).first().click({ timeout: 10000 });
  await page.waitForTimeout(500);
}

/** Select the submission mode and make sure it stays selected: continuing in the default (physical) mode would test the wrong flow. */
async function selectMode(page, mode) {
  const radio = page.locator(mode.radio).first();
  await radio.waitFor({ state: "attached", timeout: 20000 }).catch(() => {
    throw new StopCase(`${mode.label} option (${mode.radio}) not found on the form`, "mode-missing");
  });
  if (await radio.isChecked()) return;
  if (await radio.isDisabled()) throw new StopCase(`${mode.label} option is disabled on the form`, "mode-disabled");
  // A real click: the form's click handlers show/hide and lock the fields of the mode.
  await radio.click({ timeout: 5000 }).catch(() => radio.evaluate((el) => el.click()));
  await page.waitForTimeout(800);
  if (!(await radio.isChecked())) throw new StopCase(`${mode.label} option could not be selected`, "mode-not-selected");
  console.log(`ℹ️ Submission mode selected: ${mode.label}`);
}

/** Choose whether a physical PAN card is wanted. */
async function selectPhysicalPan(page, value) {
  const selector = normalizePhysicalPanCardRequired(value) === "N" ? "#appli_epan_op1_n" : "#appli_epan_op1_y";
  const radio = page.locator(selector).first();
  await radio.click({ timeout: 5000 }).catch(() => radio.evaluate((el) => el.click()));
  if (!(await radio.isChecked())) throw new StopCase(`PAN card option ${selector} could not be selected`, "pan-card-option");
}

async function selectPhotoConsent(page, value) {
  if (!value) return; // left unselected on purpose: the form must ask for it
  const wanted = /^y/i.test(value) ? "Y" : "N";
  await page.locator("#consentEkyc").selectOption(wanted, { timeout: 5000 });
}

/** The form preselects a vendor for e-Sign; the Excel column only overrides it ("none" = leave it unselected). */
async function selectVendor(page, value) {
  const vendor = page.locator("#esignVendor").first();
  const options = await vendor.locator("option").evaluateAll((list) => list.map((o) => ({ value: o.value, label: (o.textContent || "").trim() })));
  const same = (o) => o.value.toLowerCase() === value.toLowerCase() || o.label.toLowerCase() === value.toLowerCase();
  if (value) {
    const match = options.find(same);
    if (!match) throw new StopCase(`e-Sign vendor "${value}" is not in the list: ${options.map((o) => o.label).join(", ")}`, "esign-vendor");
    await vendor.selectOption(match.value, { timeout: 5000 });
  } else {
    const current = await vendor.inputValue().catch(() => "");
    const first = options.find((o) => o.value && o.value !== "none");
    if ((!current || current === "none") && first) await vendor.selectOption(first.value, { timeout: 5000 });
  }
}

async function selectIncome(page, form, income) {
  if (!isSalary(income)) {
    await form.fillContactAndOtherDetails({ incomeCheckbox: income });
    return;
  }
  // Salary is not in PANApplicationForm.fillContactAndOtherDetails()
  const salary = page.locator("#sal_id").first();
  if (!(await salary.isChecked())) await salary.click({ timeout: 5000 }).catch(() => salary.evaluate((el) => el.click()));
  if (!(await salary.isChecked())) throw new StopCase("Salary could not be selected as source of income", "salary-income");
}

const hasOffice = (data) => Object.values(data.opAddress || {}).some((v) => text(v));

/** The details before the uploads and the declaration. Safe to run again after a page reload. */
async function fillDetails(ctx) {
  const { page, form, data, row, mode, isEkyc, check } = ctx;
  const individual = data.individual49A;

  await openTab(page, "Personal Details");
  await selectMode(page, mode);
  if (isEkyc) await selectPhotoConsent(page, text(row[COL.photoConsent]));
  else await selectVendor(page, text(row[COL.vendor]));
  await check(`${mode.label} selection`, "mode-selection");
  await selectPhysicalPan(page, data.physicalPanCardRequired);
  // e-KYC: the form locks "Name as per Aadhaar"
  await form.fillAadhaarAndParentDetails({ ...individual, aadhaarName: isEkyc ? "" : individual.aadhaarName });
  await check("personal details", "personal-details");

  await openTab(page, "Contact & other details");
  await selectIncome(page, form, data.incomeCheckbox);
  if (!isEkyc) await form.selectCommunicationAddressType(individual.communicationAddressType);
  await check("contact and other details", "contact-details");
  if (!isEkyc) {
    await form.fillResidenceAddress(data.residenceAddress);
    await check("residence address", "residence-address");
  }
  if (hasOffice(data)) {
    const officeName = page.locator("#ofc_name").first();
    if (text(row[COL.officeName]) && (await officeName.count())) {
      await officeName.fill(text(row[COL.officeName]), { timeout: 5000 });
      await page.keyboard.press("Tab");
    }
    await form.fillOperatingAddress(data.opAddress);
    await check("office address", "office-address");
  }
  await form.fillTelephoneDetails(data.telephone);
  await form.fillIndividualResidencyAndTaxDetails(individual);
  // RA = No is the default (e-KYC also locks it). Clicking it again makes the form ask for the RA title, so click only if needed.
  if (!isEkyc && !(await page.locator("#rep_ase_no").isChecked())) await form.selectRepresentativeAssessee("N");
  await check("telephone and residency details", "telephone-residency");

  await openTab(page, "AO Code");
  if (isEkyc) {
    const pin = page.locator("#res_pin_code_ekyc").first();
    if (await pin.isVisible().catch(() => false)) {
      await pin.fill(text(row[COL.aadhaarPin]), { timeout: 5000 });
      await page.keyboard.press("Tab");
    } else {
      console.log("ℹ️ PIN code as per Aadhaar is not asked (income is Salary)");
    }
  }
  await form.fillAOCodeDetails({ areaCode: data.areaCode, aoType: data.aoType, rangeCode: data.rangeCode, aoNumber: data.aoNumber });
  await check("AO code details", "ao-details");

  await openTab(page, "Document details");
  if (!isEkyc) {
    await form.fillDocumentDetails({ poi: data.poi, poa: data.poa, pob: data.pob });
    await check("document details", "document-details");
  }
}

// ==================== UPLOADS (e-Sign) ====================
/** Absolute path of a file named in the Excel (a name in testdata/Upload-files, or a path from the project folder). */
function uploadFile(name) {
  const found = [path.join(UPLOAD_DIR, name), path.resolve(PROJECT, name)].find((p) => fs.existsSync(p));
  if (!found) throw new StopCase(`Upload file not found: "${name}" (put it in testdata/Fullform/Upload-files)`, "upload-file-missing");
  return found;
}

/**
 * Values the applicant filled in, to see whether the reload after an upload lost any.
 * form.elements, not "#fullForm input": the portal's HTML leaves the later tabs outside the <form> element.
 */
const formValues = (page) =>
  page.evaluate(() =>
    Object.fromEntries(
      [...document.getElementById("fullForm").elements]
        .filter((el) => el.id && /^(INPUT|SELECT)$/.test(el.tagName) && !["hidden", "button", "submit", "file"].includes(el.type))
        .map((el) => [el.id, /^(radio|checkbox)$/.test(el.type) ? (el.checked ? "checked" : "") : el.value === "none" ? "" : el.value])
    )
  );

/** The portal's red message in an upload form, if it is an error (a file name there means the document was uploaded). */
async function uploadError(page, formSelector) {
  const messages = await page
    .locator(`${formSelector} [style*="color:red"], ${formSelector} [style*="color: red"]`)
    .evaluateAll((els) => els.map((el) => (el.innerText || el.textContent || "").replace(/\s+/g, " ").trim()).filter(Boolean))
    .catch(() => []);
  return messages.find(
    (m) => !/success/i.test(m) && /invalid|not |cannot|exceed|should|error|fail|only|kindly|please|size|format|corrupt|password|protected|dimension|dpi/i.test(m)
  );
}

async function upload(ctx, { label, formSelector, button, files }) {
  const { page, check, dialog } = ctx;
  await openTab(page, "Document details");
  for (const [input, file] of files) {
    if (input !== files[0][0]) await page.locator("#addFile").click({ timeout: 5000 });
    await page.locator(input).setInputFiles(file);
  }
  await check(`${label} selection`, "upload-selection"); // e.g. "Kindly upload PDF file with .pdf extension"

  // Upload = save the form (AJAX), then submit the upload form, which reloads the page.
  const reloaded = page.waitForNavigation({ waitUntil: "domcontentloaded", timeout: 60000 }).then(() => true, () => false);
  await clickVisibleWithOverlayGuard(page, button, 20000);
  await Promise.race([reloaded, dialog.next()]);
  await check(`${label} upload`, "upload"); // e.g. "Please select a file and then click on upload"
  if (!(await reloaded)) throw new StopCase(`${label} upload: the page did not reload within 60 seconds`, "upload-no-response");

  await page.waitForLoadState("load", { timeout: 30000 }).catch(() => {});
  await page.waitForTimeout(1000);
  const error = await uploadError(page, formSelector);
  if (error) throw new StopCase(`Inline: ${label} upload: ${error}`, "upload-rejected");
  console.log(`ℹ️ ${label} uploaded: ${files.map(([, f]) => path.basename(f)).join(", ") || "-"}`);
}

/** Photo, signature and supporting documents. A blank cell presses Upload without choosing a file. */
async function uploadDocuments(ctx) {
  const { page, row, mode } = ctx;
  await openTab(page, "Document details");
  if (!(await page.locator("#photoUpload").first().isVisible().catch(() => false))) {
    throw new StopCase("Upload section is not shown on the Document details tab", "upload-section-missing");
  }
  const before = await formValues(page);
  const one = (input, column) => (text(row[column]) ? [[input, uploadFile(text(row[column]))]] : []);
  const documents = text(row[COL.documents]).split(";").map((f) => f.trim()).filter(Boolean).slice(0, 5);

  await upload(ctx, { label: "Photo", formSelector: "#photoUploadForm", button: "#photoUpload", files: one("#image", COL.photo) });
  await upload(ctx, { label: "Signature", formSelector: "#signUploadForm", button: "#signUpload", files: one("#imageSign", COL.signature) });
  await upload(ctx, {
    label: "Supporting document",
    formSelector: "#DocsUploadForm",
    button: "#docsUpload",
    files: documents.map((f, i) => [`#doc${i + 1}`, uploadFile(f)]),
  });

  const after = await formValues(page);
  const lost = Object.keys(before).filter((id) => before[id] && !after[id]);
  if (lost.length || !(await page.locator(mode.radio).first().isChecked())) {
    console.log(`⚠️ Filling the details again: the reload after the uploads lost ${lost.join(", ") || "the submission mode"}`);
    await fillDetails(ctx);
  }
}

// ==================== DECLARATION ====================
function capacityOf(declaration) {
  const value = text(declaration).toUpperCase();
  if (!value || value === "SELF") return "Self";
  if (value.includes("ASSESSEE")) return "Representative Assessee";
  if (value.includes("AUTHORI")) return "Authorized Representative";
  return text(declaration);
}

async function fillDeclaration(ctx) {
  const { page, form, data, check } = ctx;
  await openTab(page, "Document details");
  const capacity = capacityOf(data.declaration);
  const found = await page
    .locator("#capacityVerifier option")
    .evaluateAll((list, want) => (list.find((o) => (o.textContent || "").trim().toLowerCase() === want.toLowerCase()) || {}).value, capacity);
  if (!found) throw new StopCase(`Declaration capacity "${capacity}" is not in the list`, "declaration-capacity");
  await page.locator("#capacityVerifier").selectOption(found, { timeout: 5000 });
  await page.waitForTimeout(500);
  await check("declaration capacity", "declaration");

  // "Self" fills the name itself; fill it only where the form left it blank and editable
  for (const [selector, value] of [["#verifierName", data.declarationName], ["#declarationName", data.name], ["#designation", data.designation]]) {
    const field = page.locator(selector).first();
    if (!text(value) || !(await field.count()) || !(await field.isEditable().catch(() => false))) continue;
    if (text(await field.inputValue())) continue;
    await field.fill(text(value), { timeout: 5000 });
    await page.keyboard.press("Tab");
  }
  if (text(data.place)) await form.placeField.first().fill(text(data.place), { timeout: 5000 });
  await page.keyboard.press("Tab");
  const declarationCheck = page.locator("#declarationCheck").first();
  if (await declarationCheck.count()) await declarationCheck.check({ timeout: 5000 }).catch(() => {});
}

// ==================== AFTER THE PAYMENT ====================
/** What the current page is: the OTP page, the acknowledgement page, or a step on the way. */
const pageState = (page) =>
  page.evaluate(() => {
    const visible = (el) => {
      const style = getComputedStyle(el);
      const box = el.getBoundingClientRect();
      return style.display !== "none" && style.visibility !== "hidden" && box.width > 0 && box.height > 0;
    };
    const otp = /(^|[^a-z])otp([^a-z]|$)|one[\s-]*time\s*(password|pin)/i;
    const words = (el) => [el.id, el.name, el.placeholder, el.title, el.value, el.innerText].filter((v) => typeof v === "string").join(" ").replace(/([a-z])([A-Z])|_/g, "$1 $2");
    const inputs = [...document.querySelectorAll("input")].filter((el) => /^(text|tel|number|password)$/.test(el.type) && visible(el));
    const buttons = [...document.querySelectorAll("button, input[type=button], input[type=submit], a.btn")].filter(visible);
    const field = inputs.find((el) => otp.test(words(el)) || /txtotp|otpvalue|enterotp|otpno/i.test(el.id + el.name));
    const button = buttons.find((el) => otp.test(words(el)));
    const label = (el) => (el.innerText || el.value || el.placeholder || el.id || el.name || "").replace(/\s+/g, " ").trim();
    return {
      url: location.href,
      otpField: field ? field.id || field.name || label(field) : "",
      otpButton: button ? label(button) : "",
      acknowledgement: /generatePdf\.html/i.test(location.href) || !!document.querySelector("#submitPdf, #formForDownload, button[onclick*=downloadPDF]"),
    };
  });

const latestPage = (page) => page.context().pages().filter((p) => !p.isClosed()).pop() || page;

/** Keep the OTP page (screenshot, HTML, its fields and buttons): the steps after the OTP will be built from it. */
async function saveOtpPage(page, testCaseNo) {
  const base = path.join(otpPageDir(), text(testCaseNo).replace(/[^a-z0-9._-]+/gi, "_"));
  await page.screenshot({ path: `${base}.png`, fullPage: true }).catch(() => {});
  fs.writeFileSync(`${base}.html`, await page.content());
  fs.writeFileSync(`${base}.json`, JSON.stringify({ url: page.url(), controls: await getVisibleActionControls(page) }, null, 2));
  return path.relative(PROJECT, `${base}.png`).split("\\").join("/");
}

/** From the first page after the payment to the OTP page: give the consents and authenticate, but never press an OTP button. */
async function advanceToOtpPage(ctx, firstPage) {
  const { mode, data } = ctx;
  let page = firstPage;
  const path_ = [];
  for (let step = 0; step < 8; step += 1) {
    page = latestPage(page);
    await page.waitForLoadState("domcontentloaded", { timeout: 30000 }).catch(() => {});
    await page.waitForTimeout(2000);

    const failure = await captureTerminalFailureMessage(page);
    if (failure) throw new StopCase(`Application stopped after the payment: ${failure}`, "aadhaar-authentication");

    const state = await pageState(page);
    path_.push(state.url.replace(/\?.*$/, "").split("/").pop());
    if (state.otpField || state.otpButton) {
      const saved = await saveOtpPage(page, data.testCaseNo);
      const what = state.otpField ? `field "${state.otpField}"` : `button "${state.otpButton}"`;
      return `OTP page displayed (${what}). Saved: ${saved}`;
    }
    if (state.acknowledgement) {
      await saveOtpPage(page, data.testCaseNo);
      throw new StopCase(`No OTP page: ${mode.label} went straight to the acknowledgement page (OTP bypassed?). Pages: ${path_.join(" > ")}`, "otp-bypassed");
    }

    for (const box of await page.locator("input[type=checkbox]").all()) {
      const isConsent = /consent|agree|declar/i.test(`${await box.getAttribute("id")} ${await box.getAttribute("name")}`);
      if (isConsent && !(await box.isChecked().catch(() => true))) {
        await box.check({ timeout: 5000 }).catch(() => box.evaluate((el) => el.click()));
      }
    }
    const clicked = await clickVisibleWithOverlayGuard(
      page,
      [
        "#submitAadhaarFullForm",
        'button:has-text("Authenticate")',
        'input[type="submit"][value*="Authenticate" i]',
        'button:has-text("e-KYC")',
        'button:has-text("eKYC")',
        'button:has-text("e-Sign")',
        'button:has-text("eSign")',
        'input[type="submit"][value*="sign" i]',
        'button:has-text("Continue")',
        'input[type="submit"][value*="Continue" i]',
        'button:has-text("Proceed")',
        'input[type="submit"][value*="Proceed" i]',
      ],
      20000
    );
    if (!clicked) break;
  }
  const controls = await getVisibleActionControls(page).catch(() => []);
  throw new StopCase(
    `OTP page not reached after the payment. Pages: ${path_.join(" > ")}. Buttons on the last page: ${controls.map((c) => c.text || c.id).join(", ") || "none"}`,
    "otp-page-not-reached"
  );
}

// ==================== ONE TEST CASE ====================
/** From the first page to the applicant form: basic details and token. */
async function registerAndOpenForm(ctx) {
  const { page, form, data, check, saveToken } = ctx;
  await form.navigateToForm();
  await form.handlePermissionDialog();
  await form.selectPANType(data.panType);
  await form.selectCategory(data.category);
  await form.fillInitialFirstName(data.firstName);
  await form.fillInitialMiddleName(data.middleName);
  await form.fillLastName(data.lastName);
  await form.fillDateOfBirth(data.dob);
  await check("basic DOB validation", "dob-validation");
  await form.fillEmail(data.email);
  await form.fillMobileNumber(data.mobileNumber);
  if (data.consent) await form.checkConsent();
  await form.submitForm();
  await check("basic contact submit", "basic-submit-error");

  await page.waitForLoadState("domcontentloaded", { timeout: 15000 }).catch(() => {});
  await page.waitForTimeout(1000);
  if (await page.locator("#NewToken").count()) {
    await clickVisibleWithOverlayGuard(page, "#NewToken", 30000);
    await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
    await page.waitForTimeout(1000);
  }
  let token = await captureTokenNumber(page);
  // "Continue with PAN Application Form", until the applicant form (it has the submission modes) is open
  for (let i = 0; i < 3 && !(await page.locator("#eVerfication1").count()); i += 1) {
    if (!(await clickVisibleWithOverlayGuard(page, ["button#submitForm", "#submitForm"], 30000))) break;
    await page.waitForLoadState("networkidle", { timeout: 20000 }).catch(() => {});
    await page.waitForTimeout(1500);
    token = token || (await captureTokenNumber(page));
  }
  token = token || (await captureTokenNumber(page));
  if (token) saveToken(token);
  if (!(await page.locator("#eVerfication1").count())) {
    const said = (await page.locator("h5").allInnerTexts().catch(() => [])).map((t) => t.trim()).find((t) => /cannot be processed|try after|error|unavailable/i.test(t));
    throw new StopCase(`ENV: the applicant form did not open.${said ? ` The portal says: "${said}"` : ""} URL: ${page.url()}`, "form-not-opened");
  }
}

/** The DigiLocker announcement covers the form when it opens (UAT, seen 2026-12-14): close it whenever it is in the way. */
async function closeAnnouncements(page) {
  const popup = page.locator("#digilockerPopup");
  await page.addLocatorHandler(popup, async () => {
    await popup.getByRole("button", { name: /back to application/i }).click({ timeout: 10000 });
    console.log("ℹ️ DigiLocker announcement closed");
  });
}

/** The messages next to the fields marked red on submit, on every tab ("Kindly fill all the mandatory fields" does not name them). */
const highlightedFields = (page) =>
  page
    .evaluate(() => [
      ...new Set([...document.querySelectorAll('.has-error [id$="_error"]')].map((el) => el.textContent.replace(/\s+/g, " ").trim()).filter(Boolean)),
    ])
    .catch(() => []);

/** Dialogs: accepted at once and kept for the next check. */
function watchDialogs(page, form, testCaseNo) {
  const state = { message: null, waiters: [], next: () => new Promise((resolve) => (state.message ? resolve() : state.waiters.push(resolve))) };
  page.on("dialog", async (dialog) => {
    const message = dialog.message();
    await dialog.accept().catch(() => {});
    if (/^\s*Kindly save your details to avoid data lose/i.test(message)) return; // periodic reminder
    console.log(`🎯 Dialog captured: "${message}"`);
    state.message = state.message || message;
    state.waiters.splice(0).forEach((resolve) => resolve());
    await form.captureDialogScreenshot(testCaseNo, message).catch(() => {});
  });
  return state;
}

function createExecutor(mode, dataManager) {
  const isEkyc = mode === MODES.EKYC;

  return async function executeTestCase(page, row, index) {
    const rowIndex = typeof row.__rowIndex === "number" ? row.__rowIndex : index;
    const data = dataManager.buildTestDataObject(row);
    // An option or field that is not on the form must fail the case, not wait for the 30-minute test timeout
    page.setDefaultTimeout(30000);
    page.setDefaultNavigationTimeout(60000);
    const form = new PANApplicationForm(page);
    const id = data.testCaseNo;
    const dialog = watchDialogs(page, form, id);
    await closeAnnouncements(page);
    const record = (status, errorMessage) => dataManager.updateTestResult(rowIndex, { status, errorMessage });

    const ctx = {
      page, form, data, row, mode, isEkyc, dialog,
      saveToken(token) {
        console.log(`🔑 ${id} token number: ${token}`);
        dataManager.getAllTestData()[rowIndex].Token_Number = token;
      },
      /** Ends the test case when the form showed a dialog or an inline error in this step. */
      async check(step, screenshot) {
        await page.waitForTimeout(800);
        const inline = dialog.message ? null : await form.captureInlineErrors(500);
        let message = dialog.message ? `Dialog: ${dialog.message}` : inline ? `Inline: ${inline}` : "";
        if (!message) return;
        if (/highlighted in red/i.test(message)) {
          const fields = await highlightedFields(page);
          if (fields.length) message += ` Highlighted: ${fields.join(" ")}`;
        }
        console.log(`❌ ${id} ${step}: ${message}`);
        throw new StopCase(message, screenshot);
      },
    };

    console.log(`\n🔄 Executing ${id} (${mode.label})`);
    try {
      await registerAndOpenForm(ctx);
      await fillDetails(ctx);
      if (!isEkyc) await uploadDocuments(ctx);
      await fillDeclaration(ctx);

      const blank = await getBlankMandatoryFields(page);
      if (blank.length) console.log(`⚠️ ${id} blank mandatory fields before submit: ${JSON.stringify(blank)}`);
      await page.locator("#submitFormSTM").click({ timeout: 20000 });
      await ctx.check("final submit", "final-submit");

      await advancePastConfirmationStep(page, index, data.individual49A);
      await ctx.check("confirmation", "confirmation-advance");
      const afterPayment = await payThroughTestGateway(page);
      await ctx.check("payment", "payment");

      record("PASS", await advanceToOtpPage(ctx, afterPayment));
    } catch (error) {
      record("FAIL", error.message);
      await form.captureScreenshot(id, error.screenshot || "exception").catch(() => {});
      if (error instanceof StopCase || isRecoverablePageClosure(error)) return; // the assertion decides on the recorded result
      throw error;
    }
  };
}

// ==================== SPEC SET-UP ====================
/** Output workbook of this run: the same name in every worker, a new one for every run. */
function outputFileOf(name) {
  if (text(process.env.ACK_OUTPUT_FILE)) return text(process.env.ACK_OUTPUT_FILE);
  const run = process.env[STORES.form93.env];
  return `./output excel/Fullform/${name}_Results_Run_${run ? path.basename(run) : `PPID${process.ppid}`}.xlsx`;
}

/**
 * Everything an e-KYC / e-Sign spec needs.
 * @param {{ mode: "EKYC"|"ESIGN", inputFile: string, outputName: string }} cfg
 * @returns the arguments for createTestCases(), plus writeResults() for test.afterEach
 */
function setupForm93({ mode, inputFile, outputName }) {
  const dataManager = new ExcelTestDataManager(inputFile, outputFileOf(outputName));
  const min = Number(process.env.ACK_TC_MIN) || 0;
  const max = Number(process.env.ACK_TC_MAX) || Infinity;
  const fields = text(process.env.FILTER_FIELDS).split(",").map((f) => f.trim()).filter(Boolean);
  const testData = dataManager
    .loadTestData()
    .map((row, i) => ({ ...row, __rowIndex: i }))
    .filter((row) => {
      const tc = Number((text(row.Test_case_no).match(/(\d+)\D*$/) || [])[1]); // last number: Form93_eKYC_TC_01 -> 1
      return (Number.isNaN(tc) ? !min && max === Infinity : tc >= min && tc <= max) && (!fields.length || fields.includes(text(row.Field)));
    });
  return {
    testData,
    dataManager,
    execute: createExecutor(MODES[mode], dataManager),
    runScopedResults: new Map(),
    writeResults: () => dataManager.writeResultsToExcel(),
  };
}

module.exports = { setupForm93, COL, MODES, pageState, advanceToOtpPage, fillDetails, uploadDocuments, fillDeclaration, watchDialogs, StopCase };
