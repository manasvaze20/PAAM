// Page object of the Assisted module (assisted-service portal): PAN application, Individual, e-KYC and e-Sign.
//
// The portal has two applications:
//   1. A dummy client page        /PanApplication/             only the way in: choose the mode, Next x 3, Submit. Nothing is filled
//                                                              there (user, 2026-12-16). Without a mode the portal opens e-KYC.
//   2. The assisted application   /SpringBootFormHandling/...   Aadhaar + consent page -> full form -> review -> OTP page
//
// The rules below come from the portal's own scripts (js/common.js, js/basic-validation-part-1.js and -2.js, read on 2026-12-15).
// Verified live on Preprod up to the OTP page. Not seen yet: the pages after the OTP. The dummy page's result page (panRes)
// was seen with errors only.
//   - Radio buttons and checkboxes are drawn with CSS and their <input> is hidden: they need a JavaScript click.
//   - A typed date is wiped by the date picker when the field is left: dates are set through the picker.
//   - Proof of date of birth does not offer Aadhaar.
//   - e-KYC: Name as per Aadhaar, the residence address and the residential status (Resident) are locked; the office address is not shown.
//   - e-Sign: Non-resident / Not ordinarily resident forces Representative Assessee = Yes.
//   - "No income" locks the office address. Clicking the single parent option clears the parents' names.
const { config } = require("../../config/config");

const TIMEOUT = { page: 60000, upload: 60000 };

// Source of income: text in the Excel -> checkbox
const INCOME = [
  [/no income/i, "#no_income"],
  [/salary/i, "#salary"],
  [/business|profession/i, "#prof"],
  [/house/i, "#house"],
  [/capital/i, "#capital"],
  [/other/i, "#other"],
];

const text = (v) => String(v ?? "").trim();
const yes = (v) => /^(y|yes|true)$/i.test(text(v));
const today = () => {
  const d = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  return `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()}`;
};

class AssistedPANForm {
  constructor(page) {
    this.page = page;
  }

  // ==================== FIELD HELPERS ====================
  /** What can be done with a field: missing, locked (disabled, read-only or pointer-events: none) or open; and its value. */
  async stateOf(selector) {
    const field = this.page.locator(selector).first();
    if (!(await field.count())) return { missing: true };
    return field.evaluate((el) => ({
      locked: el.disabled || el.readOnly || getComputedStyle(el).pointerEvents === "none",
      checked: !!el.checked,
      value: el.value,
      label: /^(radio|checkbox)$/.test(el.type) ? (el.checked ? "selected" : "not selected") : el.tagName === "SELECT" ? el.selectedOptions[0]?.textContent.trim() || "" : el.value,
    }));
  }

  /**
   * True when the field can be changed. A field that is not on the page fails the test case, unless it is optional.
   * A locked field is fine only when it already holds what the Excel asks for (has(state)): otherwise the test would
   * pass without testing its scenario.
   */
  async isOpen(selector, { optional = false, has = () => true } = {}) {
    const state = await this.stateOf(selector);
    if (state.missing) {
      if (optional) return false;
      throw new Error(`Field ${selector} is not on the page ${this.page.url()}`);
    }
    if (state.locked) {
      if (!has(state)) throw new Error(`${selector} is locked by the form and does not have the value of the Excel (it has "${state.label}")`);
      return false;
    }
    return true;
  }

  /** Open the tab a field is on. The forms are a jQuery Steps wizard: tab #wizard-t-N shows section #wizard-p-N. */
  async showTabOf(selector) {
    const open = () =>
      this.page.locator(selector).first().evaluate((el) => {
        const section = el.closest("section[id^='wizard-p-']");
        const shown = (s) => getComputedStyle(s).display !== "none";
        if (!section) return true;
        const others = [...document.querySelectorAll("section[id^='wizard-p-']")].filter((s) => s !== section && shown(s));
        if (shown(section)) return !others.length && getComputedStyle(section).opacity === "1";
        document.getElementById(section.id.replace("-p-", "-t-"))?.click(); // ignored while another tab is still fading: clicked again
        return false;
      });
    for (let i = 0; i < 20; i += 1) {
      if (await open()) return;
      await this.page.waitForTimeout(400);
    }
    throw new Error(`The tab with ${selector} could not be opened`);
  }

  async fill(selector, value, options) {
    if (!text(value) || !(await this.isOpen(selector, { ...options, has: (s) => s.value.trim().toLowerCase() === text(value).toLowerCase() }))) return;
    await this.showTabOf(selector);
    const field = this.page.locator(selector).first();
    if (!(await field.isVisible())) throw new Error(`Field ${selector} is not shown on the form, but the Excel has "${text(value)}" for it`);
    await field.fill(text(value), { timeout: 10000 });
    await field.evaluate((el) => {
      el.dispatchEvent(new Event("change", { bubbles: true }));
      el.blur(); // the form validates on blur
    });
  }

  /** Empty a field (validation cases). */
  async clear(selector, options) {
    if (!(await this.isOpen(selector, options))) return;
    await this.page.locator(selector).first().evaluate((el) => { el.value = ""; });
  }

  async fillDate(selector, value) {
    if (!text(value) || !(await this.isOpen(selector, { has: (s) => s.value === text(value) }))) return;
    const set = await this.page.locator(selector).first().evaluate((el, date) => {
      const $ = window.jQuery;
      if ($ && $(el).data("datepicker")) $(el).datepicker("update", date);
      else el.value = date;
      el.dispatchEvent(new Event("change", { bubbles: true }));
      return el.value;
    }, text(value));
    if (set !== text(value)) throw new Error(`Date "${value}" could not be set in ${selector} (it shows "${set}")`);
  }

  /** Radio button or checkbox. Not clicked again when already selected, unless again is set. */
  async tick(selector, { optional = false, again = false } = {}) {
    const state = await this.stateOf(selector);
    if (state.checked && !again) return;
    if (!(await this.isOpen(selector, { optional, has: (s) => s.checked }))) return;
    await this.showTabOf(selector);
    await this.page.locator(selector).first().evaluate((el) => el.click());
    if (!(await this.stateOf(selector)).checked) throw new Error(`Option ${selector} could not be selected`);
  }

  /** Dropdown, by visible text: the same text, or else the only option that contains it. */
  async select(selector, value, options = {}) {
    const plain = (s) => s.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
    if (!text(value) || !(await this.isOpen(selector, { ...options, has: (s) => plain(s.label).includes(plain(text(value))) }))) return;
    const field = this.page.locator(selector).first();
    const list = await field.locator("option").evaluateAll((all) =>
      all.filter((o) => !o.disabled).map((o) => ({ value: o.value, label: (o.textContent || "").replace(/\s+/g, " ").trim() }))
    );
    const want = plain(text(value));
    const part = list.filter((o) => plain(o.label).includes(want));
    const match = list.find((o) => plain(o.label) === want) || (part.length === 1 ? part[0] : null);
    if (!match) {
      throw new Error(`"${value}" is not in the list ${selector} (${list.length} options: ${list.slice(0, 8).map((o) => o.label).join(", ")}${list.length > 8 ? ", ..." : ""})`);
    }
    await this.showTabOf(selector);
    // force: the dropdowns are styled by select2, which hides the real <select>
    await field.selectOption(match.value, { force: true, timeout: 10000 });
    await this.page.waitForTimeout(200);
  }

  // ==================== MESSAGES ====================
  /**
   * The errors the page shows: { fields: validation messages next to the fields, server: messages with a code from the server }.
   * The server writes "FRM051 : ..." on the page, or returns to the dummy page's result page (panRes) with "{ER016= ...}".
   * Errors on tabs that are not open count too. Those in a block hidden within its tab do not: choosing RA = No, for example,
   * sets errors in the hidden RA block.
   */
  async readErrors() {
    return this.page.evaluate(() => {
      const clean = (el) => (el.textContent || "").replace(/\s+/g, " ").trim();
      const hiddenBlock = (el) => {
        for (let up = el; up && !up.matches("section[id^='wizard-p-'], body"); up = up.parentElement) if (getComputedStyle(up).display === "none") return true;
        return false;
      };
      const fields = [...document.querySelectorAll("[id^='error_'], [id$='_error'], #authMobile_span")]
        .filter((el) => !hiddenBlock(el) && el.style.color !== "green" && clean(el))
        .map(clean);
      const server = [...document.querySelectorAll("p, span, h3, h4, h5, div")]
        .filter((el) => !el.children.length && /^[A-Z]{2,6}\d{3}\s*[:-]/.test(clean(el)) && el.offsetParent !== null)
        .map(clean);
      if (/\/panRes$/i.test(location.pathname)) {
        for (const [, code, message] of document.body.innerText.matchAll(/\{\s*([A-Z]+\d+)\s*=\s*([^}]*)\}/g)) server.push(`${code}: ${message.trim()}`);
      }
      return { fields: [...new Set(fields)], server: [...new Set(server)] };
    });
  }

  // ==================== 1. DUMMY CLIENT PAGE ====================
  async openDummyPage() {
    await this.page.goto(config.assistedURL, { waitUntil: "load", timeout: TIMEOUT.page });
    return (await this.page.locator("#ekycmode").count()) > 0;
  }

  /** Choose the mode, click Next to the last tab and submit: the portal goes on to the assisted application. */
  async passDummyPage(isEkyc) {
    await this.tick(isEkyc ? "#ekycmode" : "#esignmode");
    const submit = this.page.locator("#wizard button[type=submit]").first();
    for (let i = 0; i < 6 && !(await submit.isVisible()); i += 1) {
      await this.page.locator("a[href='#next']").click({ timeout: 10000 });
      await this.page.waitForTimeout(800); // the tab fades in
    }
    await submit.click({ timeout: 10000 });
  }

  isAadhaarPageOpen() {
    return this.page.locator("#aadhaarNo_1").count().then((n) => n > 0);
  }

  // ==================== 2. AADHAAR, APPLICANT AND CONSENT ====================
  async fillAadhaarPage(data) {
    const parts = [data.aadhaar.slice(0, 4), data.aadhaar.slice(4, 8), data.aadhaar.slice(8, 12)];
    for (const [i, part] of parts.entries()) await this.page.locator(`#aadhaarNo_${i + 1}`).fill(part);
    if (!data.isEkyc) await this.fill("#name_card_aadhaar", data.aadhaarName);
    await this.fill("#f_name", data.firstName);
    await this.fill("#m_name", data.middleName);
    await this.fill("#l_name", data.lastName);
    await this.fillDate("#date_of_birth", data.dob);
    await this.select("#gender", data.gender);
    await this.tick("#type"); // consent: enables Submit
  }

  async submitAadhaarPage() {
    await this.page.locator("#Register").click({ timeout: 10000 });
  }

  isFormOpen() {
    return this.page.locator("#submitBtn").count().then((n) => n > 0);
  }

  // ==================== 3. FULL FORM ====================
  async fillApplicationForm(data) {
    await this.fillSingleParent(data);
    await this.fillParentNames(data);
    await this.tick(/^m/i.test(data.parentOnCard) ? "#mother" : "#father");

    await this.fillIncomeAndContact(data);
    await this.fill("#landline_num", data.landline);
    await this.fillResidentialStatus(data);
    await this.select("#addressForCommunication", data.communicationAddress);
    if (!data.isEkyc) {
      await this.fillAddress(data.residence, { lines: ["#rFlat", "#rName", "#rRoad", "#rArea", "#rtown"], country: "#rcountry_name", state: "#rstate", pin: "#res_pin_code", zip: "#res_zip_code" });
    }
    await this.fillAddress(data.office, { lines: ["#oFlat", "#oName", "#oRoad", "#oArea", "#oCity"], country: "#country_name_ofc", state: "#ofc_state", pin: "#ofc_pin_code", zip: "#ofc_zip_code" });
    await this.tick(data.ra.appointed ? "#chkRAYes" : "#chkRANo");
    if (data.ra.appointed) await this.fillRepresentative(data.ra);

    if (data.isEkyc) await this.fill("#AO_pin_code_Val", data.aadhaarPin, { optional: true });
    // The form looks up the AO code of the PIN code in the background and fills it in: wait, then enter the one of the Excel
    await this.page.waitForLoadState("networkidle", { timeout: 15000 }).catch(() => {});
    await this.fillAoCode(data.ao);
    await this.select("#poi_code", data.proofs.identity);
    await this.select("#poa_code", data.proofs.address);
    await this.select("#pod_code", data.proofs.dob);

    if (data.designation) await this.fill("#designation", data.designation);
    else await this.clear("#designation");
    await this.fill("#place", data.place);
    await this.fillDate("#date", today());
  }

  /** Selecting an option clears the parents' names, so this comes before them. */
  async fillSingleParent(data) {
    if (!data.singleParent) return this.tick("#optWeekly");
    await this.tick("#optDaily");
    await this.tick(/^f/i.test(data.singleParentName) ? "#fath" : "#moth");
  }

  async fillParentNames(data) {
    for (const [who, name] of [["father", data.father], ["mother", data.mother]]) {
      for (const [part, value] of [["l", name.last], ["f", name.first], ["m", name.middle]]) {
        await this.fill(`#single_${who}_${part}_name`, value);
        await this.fill(`#re_single_${who}_${part}_name`, value, { optional: true });
      }
    }
  }

  async fillIncomeAndContact(data) {
    await this.tick(data.physicalCard ? "#appli_epan_op1_y" : "#appli_epan_op1_n");
    const income = INCOME.find(([name]) => name.test(data.income));
    if (income) await this.tick(income[1]);
    await this.select("#tel_num_isdcode", data.isdCode);
    await this.fill("#tel_num_stdcode", data.stdCode);
    await this.fill("#tel_num", data.mobile);
    await this.fill("#email_id", data.email);
  }

  async fillResidentialStatus(data) {
    const status = data.residentialStatus.toLowerCase();
    const option = /not ordinar/.test(status) ? "#resident_O" : /non/.test(status) ? "#resident_X" : "#resident_R";
    await this.tick(option);
    await this.fill("#pass_num", data.passport);
    await this.fill("#tin_num", data.tin);
  }

  /** The country comes before state, PIN and zip: choosing it resets them. Choosing the state empties the PIN. */
  async fillAddress(address, fields) {
    const lines = [address.flat, address.building, address.road, address.area, address.town];
    for (const [i, line] of lines.entries()) await this.fill(fields.lines[i], line);
    await this.select(fields.country, address.country);
    // e-Sign asks to confirm a country other than India
    const confirm = this.page.locator("#dialogBox [onclick*='reconfirmSelection']").first();
    if (await confirm.isVisible().catch(() => false)) await confirm.click({ timeout: 10000 });
    await this.select(fields.state, address.state);
    await this.fill(fields.pin, address.pin);
    if (fields.zip) await this.fill(fields.zip, address.zip);
  }

  async fillRepresentative(ra) {
    await this.fill("#ra_l_name", ra.last);
    await this.fill("#ra_f_name", ra.first);
    await this.fill("#ra_m_name", ra.middle);
    await this.fill("#raPAN", ra.pan); // PAN or Aadhaar of the RA, not both
    await this.fill("#raAadhaar", ra.aadhaar);
    await this.fillAddress(ra.address, { lines: ["#raFlat", "#raName", "#raRoad", "#raArea", "#raCity"], country: "#country_name_ra", state: "#ra_state", pin: "#ra_pin_code" });
    await this.select("#tel_num_isdcode_ra", ra.isdCode);
    await this.fill("#mobile_num_ra", ra.mobile);
    await this.fill("#tel_num_stdcode_ra", ra.stdCode);
    await this.fill("#landline_num_ra", ra.landline);
    await this.fill("#email_id_ra", ra.email);
    await this.select("#poi_code_ra", ra.proofOfIdentity);
    await this.select("#poa_code_ra", ra.proofOfAddress);
  }

  async fillAoCode(ao) {
    await this.fill("#area_code", ao.areaCode);
    await this.fill("#ao_type", ao.aoType);
    await this.fill("#range_code", ao.rangeCode);
    await this.fill("#ao_num", ao.aoNumber);
  }

  // ==================== UPLOADS ====================
  /**
   * Choose the files and press Upload. Returns the portal's error message, or "" when the upload succeeded.
   * @param {{ files: [string, string][], button: string, done: string, errors: string }} upload
   *   files: [file input, file path], done: preview picture or file name that shows the upload is complete, errors: where the portal writes its message
   */
  async upload({ files, button, done, errors }) {
    await this.showTabOf(files[0][0]);
    for (const [input, file] of files) await this.page.locator(input).setInputFiles(file, { timeout: 10000 });
    await this.page.locator(button).first().evaluate((el) => el.click());
    const read = () =>
      this.page.evaluate(([doneSelector, errorSelector]) => {
        const el = document.querySelector(doneSelector);
        // Photo / signature: the placeholder picture is replaced. Documents: the file name is shown.
        const finished = !!el && (el.tagName === "IMG" ? !/images\/profile\.png$/.test(el.getAttribute("src")) : !!el.textContent.trim());
        const messages = [...document.querySelectorAll(errorSelector)]
          .filter((e) => e.style.display !== "none" && e.style.color !== "green")
          .map((e) => e.textContent.trim())
          .filter(Boolean);
        return { finished, error: messages.join(" | ") };
      }, [done, errors]);
    for (const end = Date.now() + TIMEOUT.upload; Date.now() < end; ) {
      const state = await read();
      if (state.error) return state.error;
      if (state.finished) return "";
      await this.page.waitForTimeout(500);
    }
    return `no answer from the portal within ${TIMEOUT.upload / 1000} seconds`;
  }

  // ==================== SUBMIT, REVIEW, OTP ====================
  async submitApplicationForm() {
    await this.showTabOf("#submitBtn");
    await this.page.locator("#submitBtn").first().evaluate((el) => el.click());
  }

  isReviewOpen() {
    return this.page.locator("#confirmBtn").count().then((n) => n > 0);
  }

  async confirmReview() {
    await this.page.locator("#confirmBtn").first().click({ timeout: 10000 });
  }

  /** The OTP page: { request: button that sends the OTP, entry: field for the OTP }, null when this is another page. */
  async otpPage() {
    const visible = async (selector) => ((await this.page.locator(selector).first().isVisible().catch(() => false)) ? selector : "");
    const request = (await visible("#OTPRequest")) || (await visible("#OTPEsign"));
    const entry = await visible("#ekycOtp");
    return request || entry ? { request, entry } : null;
  }

  /** The acknowledgement number on the page (15 digits next to the word acknowledgement), or "". */
  async acknowledgementNumber() {
    const body = await this.page.locator("body").innerText().catch(() => "");
    return (body.match(/\back(?:nowledge?ment)?\b[^0-9]{0,60}(\d{15})\b/i) || [])[1] || "";
  }

  /** Ids the assisted application keeps on its pages; the transaction ID is needed for Check_Transaction_Status. */
  async applicationIds() {
    const value = (selector) => this.page.locator(selector).first().inputValue({ timeout: 1000 }).catch(() => "");
    return { transactionId: await value("#txnId"), token: await value("#tokenNo") };
  }
}

module.exports = { AssistedPANForm, text, yes };
