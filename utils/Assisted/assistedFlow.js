// Assisted module, PAN application for an Individual: the flow of one test case, for e-KYC and e-Sign.
// Used by tests/Assisted/SanityFlows/AckGen-AssistedIndividualEKYC.spec.js and ...ESign.spec.js.
// Page code and form rules: pages/Assisted/AssistedPANForm.js.
//
// Dummy client page (mode, Next x 3, Submit; nothing is filled there) -> Aadhaar, applicant and consent -> full form (uploads) -> review -> OTP page.
// On Preprod the flow stops at the OTP page and never asks for an OTP, because that sends a real SMS.
// With ASSISTED_OTP_BYPASS=1 (VT, where the OTP is bypassed) it goes on to the acknowledgement number.
const fs = require("fs");
const path = require("path");
const { test } = require("@playwright/test");
const { config } = require("../../config/config");
const { AssistedPANForm, text, yes } = require("../../pages/Assisted/AssistedPANForm");
// Shared with the Fullform module, used as they are: Excel reading / writing and the report folders
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");
const { STORES, PROJECT, fwd } = require("../Fullform/mis/lib");

// The same photo, signature and document as the Fullform module (user request 2026-12-15)
const UPLOAD_DIR = path.join(PROJECT, "testdata", "Fullform", "Upload-files");
const MODES = { EKYC: "e-KYC", ESIGN: "e-Sign" };
const WAIT_FOR_PAGE = 60000;

/** Ends the test case: a message of the form, or a step that could not be done. The assertion judges the message. */
class StopCase extends Error {}

const bypassOtp = () => yes(process.env.ASSISTED_OTP_BYPASS) || process.env.ASSISTED_OTP_BYPASS === "1";

// ==================== TEST DATA ====================
function readRow(row, isEkyc) {
  const get = (column) => text(row[column]);
  const address = (prefix) => ({
    flat: get(`${prefix}_addr1`), building: get(`${prefix}_addr2`), road: get(`${prefix}_addr3`), area: get(`${prefix}_addr4`),
    town: get(`${prefix}_town`), country: get(`${prefix}_Country_Name`), state: get(`${prefix}_state`), pin: get(`${prefix}_PinCode`), zip: get(`${prefix}_Zip Code`),
  });
  const name = (who) => ({ first: get(`${who} first name`), middle: get(`${who} middle name`), last: get(`${who} last name`) });
  return {
    isEkyc,
    firstName: get("First_name"), middleName: get("Middle_name"), lastName: get("Last_name"),
    dob: get("DateOfBirth"), gender: get("Gender"),
    aadhaar: get("Aadhaar number").replace(/\s/g, ""), aadhaarName: get("Name as per Aadhaar"),
    singleParent: yes(row["Single parent flag"]), singleParentName: get("Single parent (Mother/Father)"),
    father: name("Father"), mother: name("Mother"), parentOnCard: get("Parent's name on PAN card"),
    physicalCard: yes(row["Whether Physical PAN Card is required?"]),
    income: get("Source of income"),
    isdCode: get("Country_Code"), mobile: get("Mobile_no"), stdCode: get("Area_STD Code"), landline: get("Landline_Number"), email: get("Email_ID"),
    residentialStatus: get("Residential Status"), passport: get("Passport Number"), tin: get("Taxpayer Identification Number"),
    communicationAddress: get("Add_of_com"), residence: address("R"), office: address("O"),
    ra: {
      appointed: yes(row["Appointing Representative Assessee?"]),
      first: get("RA_First Name"), middle: get("RA_Middle Name"), last: get("RA_Last Name"), pan: get("RA_PAN"), aadhaar: get("RA_Aadhaar"),
      address: address("RA"), isdCode: get("RA_Country_Code"), mobile: get("RA_Mobile"), stdCode: get("RA_STD Code"), landline: get("RA_Landline"),
      email: get("RA_Email"), proofOfIdentity: get("RA_Proof of identity"), proofOfAddress: get("RA_Proof of address"), documents: get("RA_Document file(s)"),
    },
    aadhaarPin: get("PIN code as per Aadhaar"),
    ao: { areaCode: get("Area code"), aoType: get("AO type"), rangeCode: get("Range code"), aoNumber: get("AO No.") },
    proofs: { identity: get("Proof of identity"), address: get("Proof of address"), dob: get("Proof of date of birth") },
    photo: get("Photo file"), signature: get("Signature file"), documents: get("Supporting document file(s)"),
    designation: get("Designation"), place: get("Place"),
  };
}

function uploadFile(name) {
  const file = path.join(UPLOAD_DIR, name);
  if (!fs.existsSync(file)) throw new StopCase(`Upload file not found: "${name}" (put it in ${fwd(path.relative(PROJECT, UPLOAD_DIR))})`);
  return file;
}

const fileList = (names, max) => names.split(";").map((f) => f.trim()).filter(Boolean).slice(0, max).map(uploadFile);

// ==================== STEPS ====================
/** The message to record for what the page shows, or "". "ENV:" = the portal itself failed, so the expected result was not checked. */
async function currentError(ctx) {
  if (ctx.dialogs.length) return `Dialog: ${ctx.dialogs.join(" | ")}`;
  const { fields, server } = await ctx.form.readErrors();
  if (server.length) {
    const message = server.join(" | ");
    return /exce?ption|execption|something went wrong|unavailable|unable to connect|time(d)?[ -]?out/i.test(message) ? `ENV: ${message}` : `Inline: ${message}`;
  }
  return fields.length ? `Inline: ${fields.join(" | ")}` : "";
}

async function check(ctx) {
  const message = await currentError(ctx);
  if (message) throw new StopCase(message);
}

/** Wait until the next page is there. An error on the page ends the test case. */
async function waitFor(ctx, isThere, step) {
  for (const end = Date.now() + WAIT_FOR_PAGE; Date.now() < end; ) {
    try {
      // The portal's onload script resets fields, so a page counts as open only once it has loaded completely
      const loaded = await ctx.page.evaluate(() => document.readyState === "complete");
      if (loaded && (await isThere())) {
        await ctx.page.waitForTimeout(500);
        return;
      }
      const message = await currentError(ctx);
      if (message) throw new StopCase(message);
    } catch (error) {
      // The page is being replaced while it is read: look again
      if (error instanceof StopCase || !/context was destroyed|navigat/i.test(error.message)) throw error;
    }
    await ctx.page.waitForTimeout(500);
  }
  const pending = [...ctx.pending].map((r) => r.url().slice(0, 120));
  throw new StopCase(`ENV: ${step} did not open within ${WAIT_FOR_PAGE / 1000} seconds. Page: ${ctx.page.url()}${pending.length ? `. Still loading: ${pending.join(", ")}` : ""}`);
}

async function upload(ctx, what, options) {
  const error = await ctx.form.upload(options);
  if (error) throw new StopCase(`Inline: ${what}: ${error}`);
  console.log(`ℹ️ ${what} uploaded: ${options.files.map(([, f]) => path.basename(f)).join(", ")}`);
}

/** Photo and signature (e-Sign only), supporting documents and the RA's documents. A blank cell = not uploaded (validation cases). */
async function uploadAll(ctx) {
  const { data } = ctx;
  if (!data.isEkyc && data.photo) {
    await upload(ctx, "Photo", { files: [["#photo", uploadFile(data.photo)]], button: "#uploadphoto", done: "#profile", errors: "#error_photo" });
  }
  if (!data.isEkyc && data.signature) {
    await upload(ctx, "Signature", { files: [["#sign", uploadFile(data.signature)]], button: "#uploadsign", done: "#signature", errors: "#error_sign" });
  }
  const documents = fileList(data.documents, data.isEkyc ? 1 : 5); // e-KYC takes one document
  if (documents.length) {
    await upload(ctx, "Supporting document", {
      files: documents.map((f, i) => [`#doc${i + 1}`, f]), button: "#uploaddocuments", done: `#docDiv${documents.length}`,
      errors: "#error_doc, #error_doc1, #error_doc2, #error_doc3, #error_doc4, #error_doc5",
    });
  }
  const raDocuments = data.ra.appointed ? fileList(data.ra.documents, 2) : [];
  if (raDocuments.length) {
    await upload(ctx, "RA document", {
      files: raDocuments.map((f, i) => [`#radoc${i + 1}`, f]), button: "#uploaddocumentsra", done: `#docRaDiv${raDocuments.length}`,
      errors: "#error_doc_ra, #error_ra_doc1, #error_ra_doc2",
    });
  }
}

/** Keep a page (screenshot and HTML): the steps after the OTP will be built from it. */
async function savePage(ctx, folder, suffix = "") {
  const run = process.env[STORES.assisted.env]; // the run's report folder, chosen by reporters/mis-reporter.js
  const dir = path.join(run || path.join(STORES.assisted.root, "downloads"), folder);
  fs.mkdirSync(dir, { recursive: true });
  const base = path.join(dir, `${ctx.id.replace(/[^a-z0-9._-]+/gi, "_")}${suffix}`);
  await ctx.page.screenshot({ path: `${base}.png`, fullPage: true }).catch(() => {});
  fs.writeFileSync(`${base}.html`, await ctx.page.content());
  return fwd(path.relative(PROJECT, `${base}.png`));
}

/** VT only: ask for the OTP, enter it when the page wants one, and read the acknowledgement number. */
async function passOtp(ctx) {
  const { page, form } = ctx;
  const otp = text(process.env.ASSISTED_OTP) || "123456";
  let requested = false;
  for (const end = Date.now() + 3 * WAIT_FOR_PAGE; Date.now() < end; ) {
    try {
      const ack = await form.acknowledgementNumber();
      if (ack) return ack;
      await check(ctx);
      const otpPage = await form.otpPage();
      if (otpPage?.entry) {
        if (!(await page.locator(otpPage.entry).inputValue())) {
          await page.locator(otpPage.entry).fill(otp);
          await page.locator("#submitOTPBtn").click({ timeout: 10000 });
        }
      } else if (otpPage?.request && !requested) {
        requested = true;
        await page.locator(otpPage.request).click({ timeout: 10000 });
      }
    } catch (error) {
      if (error instanceof StopCase || !/context was destroyed|navigat/i.test(error.message)) throw error;
    }
    await page.waitForTimeout(1000);
  }
  const saved = await savePage(ctx, "otp-pages", "_after-otp");
  throw new StopCase(`No acknowledgement number after the OTP. Last page: ${page.url()} (saved: ${saved})`);
}

async function runFlow(ctx) {
  const { form, data } = ctx;
  if (!(await form.openDummyPage())) {
    const said = (await ctx.page.locator("body").innerText().catch(() => "")).replace(/\s+/g, " ").trim().slice(0, 150);
    throw new StopCase(`ENV: the dummy client page did not open. The portal says: "${said}"`); // e.g. "Server Hangup"
  }
  await form.passDummyPage(data.isEkyc);
  await waitFor(ctx, () => form.isAadhaarPageOpen(), "The Aadhaar page");
  await ctx.saveIds();

  await form.fillAadhaarPage(data);
  await form.submitAadhaarPage();
  await waitFor(ctx, () => form.isFormOpen(), "The application form");

  await form.fillApplicationForm(data);
  await check(ctx);
  await uploadAll(ctx);
  await form.submitApplicationForm();
  await waitFor(ctx, () => form.isReviewOpen(), "The review page");
  await ctx.saveIds();

  await form.confirmReview();
  await waitFor(ctx, () => form.otpPage(), "The OTP page");
  const saved = await savePage(ctx, "otp-pages");
  if (!bypassOtp()) {
    const { request, entry } = await form.otpPage();
    return `OTP page displayed (${request ? `button ${request}` : `field ${entry}`}). Saved: ${saved}`;
  }
  const ack = await passOtp(ctx);
  ctx.result.Acknowledgement_Number = ack;
  return `Acknowledgement generated: ${ack}. Saved: ${await savePage(ctx, "acknowledgements")}`;
}

// ==================== ONE TEST CASE ====================
function createExecutor(mode, dataManager) {
  return async function executeTestCase(page, row, index) {
    const rowIndex = typeof row.__rowIndex === "number" ? row.__rowIndex : index;
    page.setDefaultTimeout(30000);
    const result = dataManager.getAllTestData()[rowIndex];
    const ctx = {
      page, result, dialogs: [], pending: new Set(), id: text(row.Test_case_no), form: new AssistedPANForm(page), data: readRow(row, mode === MODES.EKYC),
      async saveIds() {
        const { transactionId, token } = await ctx.form.applicationIds();
        if (transactionId) result.Transaction_ID = transactionId;
        if (token) result.Token_Number = token;
      },
    };
    page.on("dialog", async (dialog) => {
      console.log(`🎯 Dialog captured: "${dialog.message()}"`);
      ctx.dialogs.push(dialog.message());
      await dialog.accept().catch(() => {});
    });

    page.on("request", (request) => ctx.pending.add(request));
    for (const event of ["requestfinished", "requestfailed"]) page.on(event, (request) => ctx.pending.delete(request));
    // The Google Translate widget of the Aadhaar page is not under test, and the page is not complete until it has loaded
    await page.route(/\/\/(translate|translate-pa)\.(google|googleapis)\.com\//, (route) => route.abort());

    console.log(`\n🔄 Executing ${ctx.id} (Assisted ${mode})`);
    try {
      if (bypassOtp() && /^preprod\./i.test(new URL(config.assistedURL).hostname)) {
        throw new StopCase("ENV: ASSISTED_OTP_BYPASS is set, but ASSISTED_URL is Preprod, where asking for an OTP sends a real SMS. Set ASSISTED_URL to VT.");
      }
      dataManager.updateTestResult(rowIndex, { status: "PASS", errorMessage: await runFlow(ctx) });
    } catch (error) {
      dataManager.updateTestResult(rowIndex, { status: "FAIL", errorMessage: error.message });
      // Attached to the test: the MIS reporter keeps the attachments of failed tests as evidence
      const shot = test.info().outputPath(`${ctx.id}.png`);
      if (await page.screenshot({ path: shot, fullPage: true }).then(() => true, () => false)) {
        await test.info().attach("page when the test case stopped", { path: shot, contentType: "image/png" });
      }
      if (!(error instanceof StopCase)) throw error; // otherwise the assertion decides on the recorded message
    }
  };
}

// ==================== SPEC SET-UP ====================
/** Output workbook of this run: the same name in every worker, a new one for every run. */
function outputFileOf(name) {
  if (text(process.env.ACK_OUTPUT_FILE)) return text(process.env.ACK_OUTPUT_FILE);
  const dir = path.join(PROJECT, "output excel", "Assisted");
  fs.mkdirSync(dir, { recursive: true });
  const run = process.env[STORES.assisted.env];
  return path.join(dir, `${name}_Results_Run_${run ? path.basename(run) : `PPID${process.ppid}`}.xlsx`);
}

/**
 * Everything an Assisted spec needs. ACK_TC_MIN / ACK_TC_MAX, FILTER_FIELDS and ACK_OUTPUT_FILE work as in the Fullform specs.
 * @param {{ mode: "EKYC"|"ESIGN", inputFile: string, outputName: string }} cfg
 * @returns the arguments for createTestCases(), plus writeResults() for test.afterEach
 */
function setupAssisted({ mode, inputFile, outputName }) {
  const dataManager = new ExcelTestDataManager(inputFile, outputFileOf(outputName));
  const min = Number(process.env.ACK_TC_MIN) || 0;
  const max = Number(process.env.ACK_TC_MAX) || Infinity;
  const fields = text(process.env.FILTER_FIELDS).split(",").map((f) => f.trim()).filter(Boolean);
  const testData = dataManager
    .loadTestData()
    .map((row, i) => ({ ...row, __rowIndex: i }))
    .filter((row) => {
      const number = Number((text(row.Test_case_no).match(/(\d+)\D*$/) || [])[1]); // Assisted_eKYC_TC_01 -> 1
      return number >= min && number <= max && (!fields.length || fields.includes(text(row.Field)));
    });
  return {
    testData,
    dataManager,
    execute: createExecutor(MODES[mode], dataManager),
    runScopedResults: new Map(),
    writeResults: () => dataManager.writeResultsToExcel(),
  };
}

module.exports = { setupAssisted, readRow, runFlow };
