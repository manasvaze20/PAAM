const { expect } = require("@playwright/test");
const { config } = require("../../config/config.js");

class PANApplicationForm {
  constructor(page) {
    this.page = page;
    this.raIdentifierPreparation = null;
    
    // ==================== BASIC APPLICANT DETAILS ====================
    this.panTypeDropdown = page.locator('#type');
    this.categoryDropdown = page.locator('#cat_applicant1');
    this.initialFirstNameField = page.locator('#f_name_end, input[name="firstName"]');
    this.initialMiddleNameField = page.locator('#m_name_end, input[name="middleName"]');
    this.lastNameField = page.locator('#l_name_end');
    this.dateOfBirthField = page.locator('#date_of_birth_reg');
    this.emailField = page.locator('#email_id2');
    this.mobileNumberField = page.locator('#rvContactNo');
    this.aadhaarLastFourField = page.locator('#aadhaarNo_2');
    this.aadhaarNameField = page.locator('#rvNameAadhaar_id');
    this.genderContainer = page.locator('#select2-gender-container');
    this.singleParentYesRadio = page.locator('#single_parent_yes');
    this.singleParentNoRadio = page.locator('#single_parent_no');
    this.singleParentFatherRadio = page.locator('#single_parent_father');
    this.singleParentMotherRadio = page.locator('#single_parent_mother');
    this.fatherFirstNameField = page.locator('#faf_name, input[name="rvFatherFirstname"]');
    this.fatherMiddleNameField = page.locator('#fam_name, input[name="rvFatherMiddlename"]');
    this.fatherLastNameField = page.locator('#fal_name, input[name="rvFatherLastname"]');
    this.motherFirstNameField = page.locator('#mof_name, input[name="rvMotherFirstname"]');
    this.motherMiddleNameField = page.locator('#mom_name, input[name="rvMotherMiddlename"]');
    this.motherLastNameField = page.locator('#mol_name, input[name="rvMotherLastname"]');
    this.parentFatherRadio = page.locator('#parent_father');
    this.parentMotherRadio = page.locator('#parent_mother');
    this.consentCheckbox = page.locator('#consent');
    this.submitButton = page.locator('#submitForm');
    this.allowAllButton = page.locator('button:has-text("Allow all")');

    // ==================== COMMUNICATION ADDRESS ====================
    // Communication address flat/door input — prefer actual page id `#cFlat`,
    // include fallbacks in case of alternate ids/names in different builds
    this.regAddr1Field = page.locator('#cFlat, #C_addr1, input[name="rvCommAddFlat"]');
    // Use actual page ids when available (#cName, #cRoad, #cArea) with fallbacks
    this.regAddr2Field = page.locator('#cName, #C_addr2');
    this.regAddr3Field = page.locator('#cRoad, #C_addr3');
    this.regAddr4Field = page.locator('#cArea, #C_addr4');
    // Communication city/town is rendered as #cCountry in the live form.
    this.regTownField = page.locator('#cCountry, #cTown, #C_town, input[name="rvCommAddCity"]');
    this.regCountryDropdown = page.locator('#country_name_comm');
    this.regStateDropdown = page.locator('#state_communication');
    this.regPincodeField = page.locator('#comm_pin_code');
    this.regZipCodeField = page.locator('#comm_zip_code');

    // ==================== OFFICE ADDRESS ====================
    // Use common page ids for operating address with fallbacks to older ids
    this.opAddr1Field = page.locator('#oFlat, #O_addr1');
    this.opAddr2Field = page.locator('#oName, #O_addr2');
    this.opAddr3Field = page.locator('#oRoad, #O_addr3');
    this.opAddr4Field = page.locator('#oArea, #O_addr4');
    // Office city/town is rendered as #oCountry in the live form.
    this.opTownField = page.locator('#oCountry, #oTown, #O_town, input[name="rvOffaddCity"]');
    this.opCountryDropdown = page.locator('#country_name_ofc');
    this.opStateDropdown = page.locator('#state_office');
    this.opPincodeField = page.locator('#O_PinCode, #ofc_pin_code');
    this.opZipCodeField = page.locator('#ofc_zip_code, input[name="rvOffZipCode"], input[name="rvOffaddZip"], input[name="rvOfcZipCode"]');

    // ==================== RESIDENCE ADDRESS ====================
    this.resAddr1Field = page.locator('#rFlat, input[name="rvResaddFlat"]');
    this.resAddr2Field = page.locator('#rName, input[name="rvResaddBuilding"]');
    this.resAddr3Field = page.locator('#rRoad, input[name="rvResaddPostoffice"]');
    this.resAddr4Field = page.locator('#rArea, input[name="rvResaddLocality"]');
    this.resTownField = page.locator('#rCountry, input[name="rvResaddCity"]');
    this.resCountryContainer = page.locator('#select2-country_name-container');
    this.resStateContainer = page.locator('#select2-state-container');
    this.resPincodeField = page.locator('#res_pin_code, input[name="rvResaddPin"]');
    this.resZipCodeField = page.locator('#res_zip_code, input[name="rvResaddZip"]');

    // ==================== TELEPHONE & EMAIL ====================
    this.countryCodeDropdown = page.locator('#tel_num_isdcode, select[name="rvIsdCode"]');
    this.landlineCountryCodeDropdown = page.locator('#tel_num_isd_code, select[name="rvTelephoneIsdCode"]');
    // Main Area / STD Code field (non-RA) uses id="tel_num_stdcode"
    // with name="rvStdCode"; keep legacy fallbacks as well.
    this.areaSTDCodeField = page.locator('#tel_num_stdcode, #Area_STD_Code, #Area_STDCode, [id="Area_STD Code"], [name="Area_STD Code"], #area_std_code, input[name="rvStdCode"]');
    this.landlineNumberField = page.locator('#tel_num');
    this.emailIdField = page.locator('#email_id');
    this.residentialStatusResidentRadio = page.locator('#residential_status_r');
    this.residentialStatusNonResidentRadio = page.locator('#residential_status_n');
    this.residentialStatusOrdinarilyRadio = page.locator('#residential_status_o');
    this.passportNumberField = page.locator('#passport_num');

    // ==================== 49AA-SPECIFIC FIELDS ====================
    // Taxpayer Identification Number (TIN) is present on the 49AA form.
    // Country of Citizenship existed in older builds; keep a legacy
    // locator so the helper can no-op safely when the dropdown is gone.
    this.tinNumberField = page.locator('#tin_num');
    this.citizenshipCountryDropdown = page.locator(
      'select#countryCitizenShip49AApath, select[name="countryCitizenShip49AApath"]'
    );

    // ==================== REPRESENTATIVE AUTHORITY (RA) FIELDS ====================
    this.raPANField = page.locator('#representativePan_Id, #ra_pan_input, input[name="rvRaPan"], #RA_PAN');
    this.raAadhaarField = page.locator('#representativeAadhaar_Id, #ra_aadhaar, input[name="rvRaAadhaar"], input[name="rvAadhaarNo"]');
    this.raFirstNameField = page.locator('#representativeFirstName_Id, #ra_first_name');
    this.raMiddleNameField = page.locator('#representativeMiddleName_Id, #ra_middle_name');
    this.raLastNameField = page.locator('#representativeLastName_Id, #ra_last_name');
    this.raAddr1Field = page.locator('#ra_address_Flat_Id, #ra_addr1');
    this.raAddr2Field = page.locator('#ra_address_Name_Id, #ra_addr2');
    this.raAddr3Field = page.locator('#ra_address_Road_Id, #ra_addr3');
    this.raAddr4Field = page.locator('#ra_address_Area_Id, #ra_addr4');
    this.raTownField = page.locator('#ra_address_Town_Id, #ra_town');
    // Underlying RA Country/Region <select> backing the Select2 widget.
    // DOM examples show id="rvRAcountryId" and name values like
    // "rvRaCountry" / "rvRaCountryId"; include broad fallbacks.
    this.raCountryDropdown = page.locator('#rvRAcountryId, #rvRACountryId, select[name="rvRaCountry"], select[name="rvRaCountryId"], #ra_country');
    // Underlying RA State/Union Territory <select> backing the Select2 widget.
    // DOM examples show id="ra_address_StateCode_Id" and name="rvRaState".
    this.raStateDropdown = page.locator('#ra_address_StateCode_Id, #rvRaState, select[name="rvRaState"], select[name="ra_address_StateCode_Id"], #ra_state');
    this.raPincodeField = page.locator('#ra_address_Pincode_Id, #ra_pincode');
    this.raZipCodeField = page.locator('#ra_address_zip_Id, #ra_zip');
    // RA telephone & email section
    this.raCountryCodeDropdown = page.locator('#ra_isd_code_Id, #ra_country_code, select[name="rvRaIsdCode"], select[id*="ra_isd_code_Id"]');
    this.raAreaSTDCodeField = page.locator('#ra_std_code_Id, #ra_area_std, input[name="rvRaStdCode"], input[id*="ra_std_code"]');
    this.raLandlineField = page.locator('#ra_landline_Id, #ra_landline');
    this.raMobileField = page.locator('#ra_mobileNo_Id, #ra_mobile');
    this.raEmailField = page.locator('#ra_email_Id, #ra_email');

    // ==================== CHECKBOXES & RADIOS ====================
    this.incomeCheckbox = page.locator('#no_income');
    this.incomeBusinessCheckbox = page.locator('#buss');
    this.incomeHousePropertyCheckbox = page.locator('#inc_house');
    this.incomeOtherSourcesCheckbox = page.locator('#inc_other_sources');
    this.incomeCapitalGainsCheckbox = page.locator('#capital_gains');
    this.addCommCheckbox = page.locator('#add_comm_ca');
    this.addCommResidenceRadio = page.locator('#add_comm');
    this.addCommOfficeRadio = page.locator('#add_comm_ofc');
    this.addCommRaRadio = page.locator('#add_comm_ra');
    this.newTokenRadio = page.locator('#NewToken');
    this.existingTokenRadio = page.locator('input[type="radio"][value="0054261200"]');
    this.eVerificationCheckbox = page.locator('#eVerfication1');
    this.epanCheckbox = page.locator('#appli_epan_op1_y');
    this.epanNoCheckbox = page.locator('#appli_epan_op1_n');
    this.repAseCheckbox = page.locator('#rep_ase_yes');
    this.repAseNoRadio = page.locator('#rep_ase_no');

    // ==================== OTHER FIELDS ====================
    this.regNumberField = page.locator('#reg_num');
    this.areaCodeField = page.locator('#area_code, input[name="rvAreacode"]');
    this.aoTypeDropdown = page.locator('#ao_type, input[name="rvAotype"]');
    this.rangeCodeField = page.locator('#range_code, input[name="rvRangecode"]');
    this.aoNumberField = page.locator('#ao_num, input[name="rvAoCode"]');
    this.declarationNameField = page.locator('#verifierName, input[name="verifierName"]').first();
    this.declarationField = page.locator('#Declaration');
    this.placeField = page.locator('#verifierPlace');
    this.nameField = page.locator('#Name');
    this.designationField = page.locator('#designation, #Designation');
    this.capacityVerifierDropdown = page.locator('select#capacityVerifier, select[name="capacityVerifier"]');
    this.declarationPlaceField = page.locator('#declarationPlace, input[name="rvDeclarationPlace"]');
    this.declarationCheckbox = page.locator('#declarationCheck');

    // ==================== PROOF DOCUMENTS ====================
    this.proofOfIdentityInput = page.locator('select#poidCode, select[name="rvPoiCode"]');
    this.proofOfAddressInput = page.locator('select#poaCode, select[name="rvPorCode"]');
    this.proofOfDOBInput = page.locator('select#proof_dob_code, select[name="rvDobCode"]');
    this.raProofOfIdentityInput = page.locator('select#ra_poiCode, select[name="rvRaPoiCode"]');
    this.raProofOfAddressInput = page.locator('select#ra_poaCode, select[name="rvRaPoaCode"]');
  }

  // Forcefully make an element visible by clearing common hiding attributes/styles
  async forceShowElement(selector) {
    try {
      await this.page.evaluate((sel) => {
        const el = document.querySelector(sel);
        if (!el) return;

        const markVisible = (e) => {
          try {
            e.style.setProperty('display', '', 'important');
            e.style.setProperty('visibility', 'visible', 'important');
            e.style.setProperty('opacity', '1', 'important');
            e.removeAttribute('hidden');
            e.removeAttribute('aria-hidden');
            e.classList && e.classList.remove('hidden');
            e.classList && e.classList.remove('d-none');
            e.style.zIndex = '2147483647';
            if (!e.style.position) e.style.position = 'relative';
          } catch (err) {
            // ignore per-element errors
          }
        };

        // Apply changes to element and several ancestor levels
        let node = el;
        for (let i = 0; i < 6 && node; i++) {
          markVisible(node);
          node = node.parentElement;
        }
        // Also try to remove modal overlays if present
        const overlays = document.querySelectorAll('.modal-backdrop, .overlay, .ui-widget-overlay');
        overlays.forEach(o => {
          try { o.style.setProperty('display','none','important'); o.remove(); } catch(e){}
        });
      }, selector);
      // allow layout to stabilize
      await this.page.waitForTimeout(120);
      return true;
    } catch (err) {
      console.log('⚠️ forceShowElement failed for', selector, err.message);
      return false;
    }
  }

  // Dynamically locate the Area STD Code field when static selectors fail
  async findAreaSTDCodeElement() {
    try {
      const element = await this.page.evaluate(() => {
        const patterns = [
          '#Area_STD_Code',
          '#Area_STDCode',
          '[id="Area_STD Code"]',
          '[name="Area_STD Code"]',
          '#area_std_code'
        ];

        for (const pattern of patterns) {
          const el = document.querySelector(pattern);
          if (el && el.offsetParent !== null) { // offsetParent null = hidden
            return { id: el.id, name: el.name, selector: pattern };
          }
        }

        // If not found by pattern, search all text inputs for labels/placeholders containing "STD" or "Area"
        const inputs = Array.from(document.querySelectorAll('input[type="text"], input:not([type])'))
          .filter(inp => {
            const label = inp.placeholder || inp.title || inp.getAttribute('aria-label') || '';
            const id = inp.id || '';
            const name = inp.name || '';
            return (
              label.toLowerCase().includes('std') ||
              label.toLowerCase().includes('area') ||
              id.toLowerCase().includes('std') ||
              id.toLowerCase().includes('area') ||
              name.toLowerCase().includes('std') ||
              name.toLowerCase().includes('area')
            ) &&
            inp.offsetParent !== null &&
            !id.toLowerCase().includes('ra_'); // Exclude RA-specific fields
          });

        if (inputs.length > 0) {
          return {
            id: inputs[0].id,
            name: inputs[0].name,
            selector: inputs[0].id ? `input#${inputs[0].id}` : undefined
          };
        }

        return null;
      });

      if (element) {
        console.log('✅ Found areaSTDCode element:', element);
        return element.selector || (element.id ? `#${element.id}` : null);
      }
    } catch (err) {
      console.log('⚠️ DOM search for areaSTDCode failed:', err.message);
    }
    return null;
  }

  // ==================== NAVIGATION & PAGE SETUP ====================
  async navigateToForm() {
    const url = config.baseURL;

    // Use a small retry loop to make navigation more resilient
    // to transient network/server slowness. First attempt waits
    // for full 'load'; a second attempt (if needed) relaxes to
    // 'domcontentloaded' so tests can still proceed when heavy
    // resources are slow but the form is usable.
    const maxAttempts = 2;
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      const waitUntil = attempt === 1 ? 'load' : 'domcontentloaded';
      try {
        await this.page.goto(url, {
          waitUntil,
          timeout: 60000
        });
        return;
      } catch (e) {
        const message = (e && e.message) || '';
        const isTimeout = message.includes('Timeout');
        console.log(
          `⚠️ navigateToForm attempt ${attempt} failed (waitUntil=${waitUntil}): ${message}`
        );
        if (!isTimeout || attempt === maxAttempts) {
          // Non-timeout errors, or repeated timeouts, should still
          // surface as test failures so environment issues are visible.
          throw e;
        }
        // Brief pause before retrying with relaxed wait condition.
        await this.page.waitForTimeout(2000);
      }
    }
  }

  async handlePermissionDialog() {
    try {
      if (await this.allowAllButton.isVisible()) {
        await this.allowAllButton.click();
      }
    } catch (error) {
      console.log("No permission dialog found");
    }
  }

  // Some environments show a persistent cookie/permission banner
  // (e.g. #gotrust-cookie-banner) that can later intercept clicks
  // on the main Submit button. This helper makes a best-effort to
  // dismiss or hide that overlay before form submission.
  async dismissCookieBannerIfPresent() {
    try {
      const banner = this.page.locator('#gotrust-cookie-banner');
      if (await banner.count()) {
        // Try clicking an "Allow all" or similar button inside the banner
        const allowBtn = banner.locator('button:has-text("Allow all"), button:has-text("Accept"), button:has-text("OK")');
        if (await allowBtn.isVisible().catch(() => false)) {
          await allowBtn.click({ timeout: 2000 }).catch(() => {});
          await this.page.waitForTimeout(300);
        }

        // As a fallback, force-hide the banner so it no longer
        // intercepts pointer events on underlying controls.
        await this.page.evaluate(() => {
          const b = document.querySelector('#gotrust-cookie-banner');
          if (b) {
            try {
              b.style.setProperty('display', 'none', 'important');
              b.style.setProperty('pointer-events', 'none', 'important');
              b.remove();
            } catch (_) {}
          }
        }).catch(() => {});
      }
    } catch (e) {
      console.log('⚠️ dismissCookieBannerIfPresent error:', e.message);
    }
  }

  // ==================== BASIC APPLICANT DETAILS ====================
  async selectPANType(panType) {
    await this.panTypeDropdown.selectOption(panType);
  }

  async selectCategory(category) {
    if (!category) return;

    const targetText = String(category).trim();
    // The category dropdown is backed by a Select2 widget where the
    // underlying <select> (#cat_applicant1) is aria-hidden and marked
    // select2-hidden-accessible. Playwright's selectOption waits for
    // visibility and will time out, so we set the value directly via
    // DOM and dispatch a change event.
    try {
      await this.page.evaluate((text) => {
        const sel = document.querySelector('#cat_applicant1');
        if (!sel) return;

        const upper = text.toUpperCase();
        const options = Array.from(sel.options || []);
        const match = options.find((opt) =>
          (opt.textContent || '').trim().toUpperCase().includes(upper)
        );
        if (!match) return;

        sel.value = match.value;
        const evt = new Event('change', { bubbles: true });
        sel.dispatchEvent(evt);
      }, targetText);

      // Give Select2 a moment to reflect the selection in the UI.
      await this.page.waitForTimeout(500);
    } catch (e) {
      console.log('⚠️ selectCategory DOM fallback failed (non-blocking):', e.message);
    }
  }

  async fillLastName(lastName) {
    if (lastName) {
      await this.lastNameField.fill(String(lastName));
      await this.page.keyboard.press('Tab');
    }
  }

  async fillInitialFirstName(firstName) {
    if (firstName) {
      await this.initialFirstNameField.fill(String(firstName));
      await this.page.keyboard.press('Tab');
    }
  }

  async fillInitialMiddleName(middleName) {
    if (middleName) {
      await this.initialMiddleNameField.fill(String(middleName));
      await this.page.keyboard.press('Tab');
    }
  }

  async fillDateOfBirth(dob) {
    if (dob) {
      await this.dateOfBirthField.fill(String(dob)).then(() => 
        this.page.keyboard.press('Tab')
      );
    }
  }

  async fillEmail(email) {
    if (email) {
      await this.emailField.fill(String(email));
      await this.page.keyboard.press('Tab');
    }
  }

  async fillMobileNumber(mobileNumber) {
    if (mobileNumber) {
      await this.mobileNumberField.fill(String(mobileNumber));
      await this.page.keyboard.press('Tab');
    }
  }

  async checkConsent() {
    try {
      await this.consentCheckbox.check({ timeout: 5000 });
    } catch (e) {
      // Fallback: set checked via DOM in case element is not interactable/visible
      try {
        await this.page.evaluate(() => {
          const el = document.querySelector('#consent');
          if (el) el.checked = true;
        });
      } catch (_) {
        // ignore
      }
    }
  }

  // ==================== COMMUNICATION ADDRESS ====================
  async fillRegisteredAddress(addressData) {
    // Ensure regAddr1 is visible and scrolled into view before filling to avoid
    // timing/visibility issues observed in CI/headless runs.
    // Try to force-show the element early to mitigate hidden/overlay issues
    await this.forceShowElement('#cFlat, #C_addr1, input[name="rvCommAddFlat"]');
    try {
      await this.page.waitForSelector('#cFlat, #C_addr1, input[name="rvCommAddFlat"]', { state: 'visible', timeout: 60000 });
      await this.regAddr1Field.scrollIntoViewIfNeeded();
    } catch (err) {
      console.log('⚠️ regAddr1 visibility wait failed:', err.message);
      // Proceed and attempt to fill anyway; caller will catch any fill errors.
    }

    // If the field is not visible after waiting, try a DOM fallback to make it visible.
    try {
      const visible = await this.regAddr1Field.isVisible();
      if (!visible) {
        await this.forceShowElement('#cFlat, #C_addr1, input[name="rvCommAddFlat"]');
      }
    } catch (e) {
      // ignore
    }

    if (addressData.addr1) {
      await this.regAddr1Field.fill(String(addressData.addr1));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.addr2) {
      await this.regAddr2Field.fill(String(addressData.addr2));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.addr3) {
      await this.regAddr3Field.fill(String(addressData.addr3));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.addr4) {
      await this.regAddr4Field.fill(String(addressData.addr4));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.town) {
      await this.regTownField.fill(String(addressData.town));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.country) {
      await this.regCountryDropdown.selectOption(addressData.country);
      await this.page.waitForTimeout(3000);
    }

    // When communication country is not INDIA, the form auto-populates
    // state and pincode and enables the zip code field instead.
    const isIndiaCommunicationCountry = addressData.country &&
      String(addressData.country).trim().toUpperCase() === 'INDIA';

    if (isIndiaCommunicationCountry && addressData.state) {
      const stateText = String(addressData.state).trim();
      try {
        // Prefer selecting by visible label; fall back to value.
        let selected = false;
        try {
          await this.regStateDropdown.selectOption({ label: stateText });
          selected = true;
        } catch (_) {
          try {
            await this.regStateDropdown.selectOption(stateText);
            selected = true;
          } catch (_) {
            selected = false;
          }
        }

        // Final fallback: DOM-eval search across <select> elements for a
        // state_communication-like control and match by option text.
        // Uses fuzzy prefix matching to handle minor typos in Excel data
        // (e.g. "MAHARASTHTRA" matching dropdown option "MAHARASHTRA").
        if (!selected) {
          await this.page.evaluate((targetText) => {
            const allSelects = Array.from(document.querySelectorAll('select'));
            const upper = targetText.toUpperCase();
            const prefix = upper.slice(0, 6); // first 6 chars for typo-tolerant prefix match
            const select = allSelects.find((sel) => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('state_communication') || name.includes('state_communication');
            });
            if (!select) return;

            const options = Array.from(select.options || []);
            // Try exact/substring match first, then prefix fallback
            const match = options.find((opt) => (opt.textContent || '').trim().toUpperCase().includes(upper))
              || (prefix.length >= 4 && options.find((opt) => (opt.textContent || '').trim().toUpperCase().startsWith(prefix)));
            if (!match) return;

            select.value = match.value;
            const evt = new Event('change', { bubbles: true });
            select.dispatchEvent(evt);
          }, stateText).catch((e) => {
            console.log('⚠️ Comm State fallback selection encountered error:', e.message);
          });
        }

        await this.page.waitForTimeout(3000);
      } catch (eSelect) {
        console.log('⚠️ Comm State selection encountered error:', eSelect.message);
      }
    } else if (!isIndiaCommunicationCountry && addressData.state) {
      console.log('ℹ️ Country is not INDIA — skipping Communication State fill (auto-filled by form)');
    }

    if (isIndiaCommunicationCountry && addressData.pincode) {
      const pin = String(addressData.pincode).trim();
      // Check if field is readonly before attempting fill to avoid 5s timeout waste
      const isReadonly = await this.page.evaluate(() => {
        const el = document.querySelector('#comm_pin_code');
        return el ? el.hasAttribute('readonly') : true;
      }).catch(() => true);

      if (!isReadonly) {
        try {
          await this.regPincodeField.fill(pin, { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ regPincodeField.fill failed (non-blocking):', e.message);
        }
      } else {
        // Field is readonly — use DOM bypass directly (no change event to avoid AJAX side-effects)
        try {
          await this.page.evaluate((value) => {
            const el = document.querySelector('#comm_pin_code');
            if (el instanceof HTMLInputElement) {
              try { el.removeAttribute('readonly'); } catch (_) {}
              el.value = value;
            }
          }, pin);
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ comm_pin_code DOM bypass failed (non-blocking):', e.message);
        }
      }
    } else if (!isIndiaCommunicationCountry && addressData.pincode) {
      console.log('ℹ️ Country is not INDIA — skipping Communication Pincode fill (auto-filled by form)');
    }

    if (!isIndiaCommunicationCountry && addressData.zipCode) {
      await this.regZipCodeField.fill(String(addressData.zipCode));
      await this.page.keyboard.press('Tab');
    }
  }

  // ==================== OFFICE ADDRESS ====================
  async fillOperatingAddress(addressData) {
    // Ensure opAddr1 is visible and scrolled into view before filling
    // Force-show operating address field early
    await this.forceShowElement('#oFlat, #O_addr1');
    try {
      await this.page.waitForSelector('#oFlat, #O_addr1', { state: 'visible', timeout: 60000 });
      await this.opAddr1Field.scrollIntoViewIfNeeded();
    } catch (err) {
      console.log('⚠️ opAddr1 visibility wait failed:', err.message);
    }

    // DOM fallback to make field visible if necessary
    try {
      const visible = await this.opAddr1Field.isVisible();
      if (!visible) {
        await this.forceShowElement('#oFlat, #O_addr1');
      }
    } catch (e) {
      // ignore
    }

    if (addressData.addr1) { await this.opAddr1Field.fill(String(addressData.addr1)); await this.page.keyboard.press('Tab'); }
    if (addressData.addr2) { await this.opAddr2Field.fill(String(addressData.addr2)); await this.page.keyboard.press('Tab'); }
    if (addressData.addr3) { await this.opAddr3Field.fill(String(addressData.addr3)); await this.page.keyboard.press('Tab'); }
    if (addressData.addr4) { await this.opAddr4Field.fill(String(addressData.addr4)); await this.page.keyboard.press('Tab'); }
    if (addressData.town) { await this.opTownField.fill(String(addressData.town)); await this.page.keyboard.press('Tab'); }
    if (addressData.country) {
      await this.opCountryDropdown.selectOption(addressData.country);
      await this.page.waitForTimeout(3000);
    }

    // When a non-India country is selected, the form auto-fills state to
    // State and pincode are auto-filled by the form whenever the selected
    // country is anything other than "INDIA" (including blank/unselected).
    // Only fill them manually when country is explicitly "INDIA".
    const isIndiaCountry = addressData.country &&
      String(addressData.country).trim().toUpperCase() === 'INDIA';
    const isNonIndiaCountry = !isIndiaCountry; // used below for pincode branch

    if (isIndiaCountry && addressData.state) {
      const stateText = String(addressData.state).trim();
      try {
        let selected = false;
        try {
          await this.opStateDropdown.selectOption({ label: stateText });
          selected = true;
        } catch (_) {
          try {
            await this.opStateDropdown.selectOption(stateText);
            selected = true;
          } catch (_) {
            selected = false;
          }
        }

        if (!selected) {
          await this.page.evaluate((targetText) => {
            const allSelects = Array.from(document.querySelectorAll('select'));
            const upper = targetText.toUpperCase();
            const prefix = upper.slice(0, 6);
            const select = allSelects.find((sel) => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('state_office') || name.includes('state_office');
            });
            if (!select) return;

            const options = Array.from(select.options || []);
            const match = options.find((opt) => (opt.textContent || '').trim().toUpperCase().includes(upper))
              || (prefix.length >= 4 && options.find((opt) => (opt.textContent || '').trim().toUpperCase().startsWith(prefix)));
            if (!match) return;

            select.value = match.value;
            const evt = new Event('change', { bubbles: true });
            select.dispatchEvent(evt);
          }, stateText).catch((e) => {
            console.log('⚠️ Office State fallback selection encountered error:', e.message);
          });
        }

        await this.page.waitForTimeout(3000);
      } catch (eSelect) {
        console.log('⚠️ Office State selection encountered error:', eSelect.message);
      }
    } else {
      console.log('ℹ️ Country is not INDIA — skipping Office State fill (auto-filled by form)');
    }

    if (isIndiaCountry && addressData.pincode) {
      const pin = String(addressData.pincode).trim();
      // India: #ofc_pin_code is readonly — DOM bypass WITHOUT change event.
      // The field has onchange="fetchAOCodesFields();" which makes an AJAX call;
      // firing it here can close the page context after many runs.
      // AO codes are filled manually in Step 6b so auto-population is not needed.
      try {
        await this.page.evaluate((value) => {
          const el = document.querySelector('#O_PinCode, #ofc_pin_code, input[name="rvOffaddPin"]');
          if (el instanceof HTMLInputElement) {
            try { el.removeAttribute('readonly'); } catch (_) {}
            el.value = value;
          }
        }, pin);
        await this.page.keyboard.press('Tab');
      } catch (e) {
        console.log('⚠️ opPincodeField DOM bypass failed (non-blocking):', e.message);
      }
    } else if (!isIndiaCountry && addressData.pincode) {
      console.log('ℹ️ Country is not INDIA — skipping Office Pincode fill (auto-filled by form)');
    }
    if (addressData.zipCode) {
      await this.opZipCodeField.fill(String(addressData.zipCode));
      await this.page.keyboard.press('Tab');
    }
  }

  // ==================== TELEPHONE & EMAIL ====================
  // Helper used by telephone flows and 49AA basic contact section to set
  // the main telephone ISD/Country code based on visible option text.
  async selectTelephoneISD(ccText, candidateConfigs, fieldLabel) {
    if (!ccText) return;
    const targetText = String(ccText).trim();

    const verifySelection = async (candidate) => {
      return this.page.evaluate(({ selectSelector, containerSelector, expectedText }) => {
        const normalize = (value) =>
          String(value || '')
            .trim()
            .toUpperCase();

        const select = document.querySelector(selectSelector);
        const container = document.querySelector(containerSelector);
        const selectedOption =
          select && select.selectedIndex >= 0 ? select.options[select.selectedIndex] : null;
        const selectedText = selectedOption ? String(selectedOption.textContent || '').trim() : '';
        const renderedText = container ? String(container.textContent || '').trim() : '';
        const expected = normalize(expectedText);

        const matchesExpected = (value) => normalize(value).includes(expected);
        const hasSelected = !!selectedText && !/^[-\s]*select[-\s]*$/i.test(selectedText.replace(/_/g, ' '));
        const hasRendered = !!renderedText && !/^[-\s]*select[-\s]*$/i.test(renderedText.replace(/_/g, ' '));

        return {
          selectedText,
          renderedText,
          hiddenSelectMatches: hasSelected && matchesExpected(selectedText),
          renderedMatches: hasRendered && matchesExpected(renderedText),
        };
      }, {
        selectSelector: candidate.selectSelector,
        containerSelector: candidate.containerSelector,
        expectedText: targetText,
      }).catch(() => ({
        selectedText: '',
        renderedText: '',
        hiddenSelectMatches: false,
        renderedMatches: false,
      }));
    };

    const forceRenderFromSelectedOption = async (candidate) => {
      return this.page.evaluate(({ selectSelector, containerSelector }) => {
        const select = document.querySelector(selectSelector);
        const container = document.querySelector(containerSelector);
        if (!select || !container) return false;
        const option = select.options[select.selectedIndex];
        if (!option) return false;
        const selectedText = String(option.textContent || '').trim();
        if (!selectedText) return false;

        container.textContent = selectedText;
        container.setAttribute('title', selectedText);

        if (typeof window.$ === 'function') {
          try {
            window.$(select).trigger('change.select2');
          } catch (_) {}
        }

        return true;
      }, {
        selectSelector: candidate.selectSelector,
        containerSelector: candidate.containerSelector,
      }).catch(() => false);
    };

    for (const candidate of candidateConfigs) {
      try {
        const select = this.page.locator(candidate.selectSelector).first();
        if ((await select.count()) === 0) {
          continue;
        }

        let selected = false;
        try {
          await select.selectOption({ label: targetText }, { timeout: 3000 });
          selected = true;
        } catch (_) {
          try {
            await select.selectOption(targetText, { timeout: 3000 });
            selected = true;
          } catch (_) {
            selected = false;
          }
        }

        if (selected) {
          await this.page.waitForTimeout(500);
          const state = await verifySelection(candidate);
          if (state.hiddenSelectMatches || state.renderedMatches) {
            return;
          }
        }
      } catch (e) {
        console.log(`⚠️ ${fieldLabel} native select attempt failed:`, e.message);
      }
    }

    try {
      const success = await this.page.evaluate((target) => {
        const normalize = (value) =>
          String(value || '')
            .trim()
            .toUpperCase();
        const candidates = [
          document.querySelector('#tel_num_isd_code'),
          document.querySelector('select[name="rvTelephoneIsdCode"]'),
          document.querySelector('#tel_num_isdcode'),
          document.querySelector('select[name="rvIsdCode"]'),
        ].filter(Boolean);

        for (const select of candidates) {
          const options = Array.from(select.options || []);
          const match = options.find((opt) => normalize(opt.textContent).includes(normalize(target)));
          if (!match) {
            continue;
          }
          if (typeof window.$ === 'function') {
            try {
              window.$(select).val(match.value).trigger('change.select2').trigger('change');
              return true;
            } catch (_) {}
          }
          select.value = match.value;
          select.dispatchEvent(new Event('input', { bubbles: true }));
          select.dispatchEvent(new Event('change', { bubbles: true }));
          return true;
        }
        return false;
      }, targetText);

      if (success) {
        await this.page.waitForTimeout(500);
        for (const candidate of candidateConfigs) {
          const state = await verifySelection(candidate);
          if (state.hiddenSelectMatches || state.renderedMatches) {
            return;
          }
          if (state.hiddenSelectMatches && !state.renderedMatches) {
            await forceRenderFromSelectedOption(candidate);
            const forcedState = await verifySelection(candidate);
            if (forcedState.hiddenSelectMatches || forcedState.renderedMatches) {
              return;
            }
          }
        }
      }
    } catch (eSelect) {
      console.log(`⚠️ ${fieldLabel} selection error:`, eSelect.message);
    }

    for (const candidate of candidateConfigs) {
      try {
        const container = this.page.locator(candidate.containerSelector).first();
        if ((await container.count()) === 0) {
          continue;
        }

        await container.click({ timeout: 5000 });
        const option = this.page
          .locator('.select2-results__option')
          .filter({ hasText: targetText })
          .first();
        await option.waitFor({ state: 'visible', timeout: 10000 });
        await option.evaluate((node) => node.click());
        await this.page.waitForTimeout(500);

        const state = await verifySelection(candidate);
        if (state.hiddenSelectMatches || state.renderedMatches) {
          return;
        }
        if (state.hiddenSelectMatches && !state.renderedMatches) {
          await forceRenderFromSelectedOption(candidate);
          const forcedState = await verifySelection(candidate);
          if (forcedState.hiddenSelectMatches || forcedState.renderedMatches) {
            return;
          }
        }
      } catch (e) {
        console.log(`⚠️ ${fieldLabel} Select2 fallback failed:`, e.message);
      }
    }

    const failureStates = [];
    for (const candidate of candidateConfigs) {
      failureStates.push(await verifySelection(candidate));
    }
    throw new Error(
      `${fieldLabel} selection did not update for "${targetText}". States: ${JSON.stringify(failureStates)}`
    );
  }

  async selectSelect2Option(containerSelector, value, label = 'Select2 field') {
    if (!value) return;

    const targetText = String(value).trim();
    const container = this.page.locator(containerSelector).first();
    await container.waitFor({ state: 'visible', timeout: 10000 });

    const normalize = (text) =>
      String(text || '')
        .replace(/\s+/g, ' ')
        .trim()
        .toUpperCase();
    const targetNormalized = normalize(targetText);

    const deriveBackedSelectSelector = async () => {
      try {
        return await container.evaluate((node) => {
          if (!(node instanceof HTMLElement)) return null;

          const containerId = node.id || '';
          const match = containerId.match(/^select2-(.+)-container$/i);
          if (match && match[1]) {
            return `#${match[1]}`;
          }

          const labelledBy = node.getAttribute('aria-labelledby') || '';
          const labelledMatch = labelledBy.match(/^select2-(.+)-container$/i);
          if (labelledMatch && labelledMatch[1]) {
            return `#${labelledMatch[1]}`;
          }

          const root = node.closest('.select2-container')?.previousElementSibling;
          if (root instanceof HTMLSelectElement && root.id) {
            return `#${root.id}`;
          }

          return null;
        });
      } catch (_) {
        return null;
      }
    };

    const verifyRenderedValue = async () => {
      const renderedText = await container.innerText().catch(() => '');
      const renderedTitle = await container.getAttribute('title').catch(() => '');
      return (
        normalize(renderedText) === targetNormalized ||
        normalize(renderedTitle) === targetNormalized
      );
    };

    const backingSelectSelector = await deriveBackedSelectSelector();
    if (backingSelectSelector) {
      try {
        const updated = await this.page.evaluate(
          ({ selectSelector, target, renderedSelector }) => {
            const normalizeText = (text) =>
              String(text || '')
                .replace(/\s+/g, ' ')
                .trim()
                .toUpperCase();

            const select = document.querySelector(selectSelector);
            if (!(select instanceof HTMLSelectElement)) {
              return false;
            }

            const options = Array.from(select.options || []);
            const exact = options.find(
              (opt) => normalizeText(opt.textContent) === normalizeText(target)
            );
            const fuzzy = options.find((opt) =>
              normalizeText(opt.textContent).includes(normalizeText(target))
            );
            const match = exact || fuzzy;
            if (!match) {
              return false;
            }

            if (typeof window.$ === 'function') {
              try {
                window.$(select).val(match.value).trigger('change.select2').trigger('change');
              } catch (_) {
                select.value = match.value;
              }
            } else {
              select.value = match.value;
            }

            select.dispatchEvent(new Event('input', { bubbles: true }));
            select.dispatchEvent(new Event('change', { bubbles: true }));

            const rendered = document.querySelector(renderedSelector);
            if (rendered instanceof HTMLElement) {
              rendered.textContent = (match.textContent || '').trim();
              rendered.setAttribute('title', (match.textContent || '').trim());
            }

            return true;
          },
          {
            selectSelector: backingSelectSelector,
            target: targetText,
            renderedSelector: containerSelector,
          }
        );

        if (updated) {
          await this.page.waitForTimeout(300);
          if (await verifyRenderedValue()) {
            return;
          }
        }
      } catch (error) {
        console.log(`⚠️ ${label} hidden select fallback failed:`, error.message);
      }
    }

    await container.click({ timeout: 5000 }).catch(async () => {
      await container.evaluate((node) => node.click());
    });

    const escapeTextForRegex = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const exactPattern = new RegExp(`^\\s*${escapeTextForRegex(targetText)}\\s*$`, 'i');

    const exactOption = this.page
      .locator('.select2-results__option')
      .filter({ hasText: exactPattern })
      .first();
    const fuzzyOption = this.page
      .locator('.select2-results__option')
      .filter({ hasText: targetText })
      .first();

    const clickOption = async (option) => {
      if ((await option.count().catch(() => 0)) === 0) {
        return false;
      }
      await option.waitFor({ state: 'visible', timeout: 10000 });
      await option.evaluate((node) => node.click()).catch(async () => {
        await option.click({ timeout: 5000, force: true });
      });
      await this.page.waitForTimeout(300);
      return await verifyRenderedValue();
    };

    if (await clickOption(exactOption)) {
      return;
    }

    if (await clickOption(fuzzyOption)) {
      return;
    }

    throw new Error(`${label} option not found or not selected for "${targetText}"`);
  }

  async setRadioValue(selector, label) {
    const radio = this.page.locator(selector).first();
    await radio.waitFor({ state: 'attached', timeout: 5000 });
    await this.page.evaluate((targetSelector) => {
      const element = document.querySelector(targetSelector);
      if (!(element instanceof HTMLInputElement)) {
        return;
      }
      element.disabled = false;
      element.checked = true;
      element.dispatchEvent(new MouseEvent('click', { bubbles: true }));
      element.dispatchEvent(new Event('input', { bubbles: true }));
      element.dispatchEvent(new Event('change', { bubbles: true }));
    }, selector);
    await radio.check({ timeout: 5000 }).catch(() => {});
    console.log(`ℹ️ ${label} selected using ${selector}`);
  }

  async fillIfEditable(locator, value) {
    if (!value) return;
    const target = locator.first();
    const isDisabled = await target.isDisabled().catch(() => false);
    if (isDisabled) return;
    await target.scrollIntoViewIfNeeded().catch(() => {});
    await target.fill(String(value), { timeout: 5000 });
    await this.page.keyboard.press('Tab').catch(() => {});
  }

  async fillVisibleOrDom(selector, locator, value, label) {
    if (value === undefined || value === null || value === '') return;

    const stringValue = String(value);
    const target = locator.first();
    await target.scrollIntoViewIfNeeded().catch(() => {});

    try {
      await target.fill(stringValue, { timeout: 5000 });
      await this.page.keyboard.press('Tab').catch(() => {});
      return;
    } catch (error) {
      console.log(`⚠️ ${label} direct fill failed, using DOM fallback: ${error.message}`);
    }

    await this.page.evaluate(
      ({ targetSelector, targetValue }) => {
        const element = document.querySelector(targetSelector);
        if (!(element instanceof HTMLInputElement || element instanceof HTMLTextAreaElement)) {
          return;
        }

        const chain = [element, element.parentElement, element.closest('.form-group')]
          .filter(Boolean);

        for (const node of chain) {
          try {
            node.style.setProperty('display', '', 'important');
            node.style.setProperty('visibility', 'visible', 'important');
            node.style.setProperty('opacity', '1', 'important');
          } catch (_) {}
        }

        try { element.removeAttribute('readonly'); } catch (_) {}
        try { element.removeAttribute('disabled'); } catch (_) {}
        element.focus();
        element.value = String(targetValue || '');
        element.dispatchEvent(new Event('input', { bubbles: true }));
        element.dispatchEvent(new Event('change', { bubbles: true }));
        element.dispatchEvent(new Event('blur', { bubbles: true }));
      },
      { targetSelector: selector, targetValue: stringValue }
    );

    await this.page.keyboard.press('Tab').catch(() => {});
  }

  async selectMainTelephoneISD(ccText) {
    return this.selectTelephoneISD(
      ccText,
      [
        {
          selectSelector: '#tel_num_isdcode, select[name="rvIsdCode"]',
          containerSelector: '#select2-tel_num_isdcode-container',
        },
      ],
      'Main telephone ISD'
    );
  }

  async selectLandlineTelephoneISD(ccText) {
    return this.selectTelephoneISD(
      ccText,
      [
        {
          selectSelector: '#tel_num_isd_code, select[name="rvTelephoneIsdCode"]',
          containerSelector: '#select2-tel_num_isd_code-container',
        },
      ],
      'Landline ISD'
    );
  }

  async fillTelephoneDetails(telData) {
    // Ensure telephone fields are visible; sometimes overlays or hidden parents prevent interaction
    // Force-show only the main telephone fields (exclude RA-specific selectors)
    const mainTelSelectors = '#tel_num_isdcode, #tel_num_isd_code, #tel_num, #tin_num, input[name="rvTinNo"], #mobile_num, #tel_num_stdcode, input[name="rvStdCode"], #Area_STD_Code, #Area_STDCode, [id="Area_STD Code"], [name="Area_STD Code"], #area_std_code';
    await this.forceShowElement(mainTelSelectors);
    try {
      if (telData.countryCode) {
        await this.selectMainTelephoneISD(telData.countryCode);
      }
    } catch (e) {
      console.log('⚠️ main countryCode select failed:', e.message);
    }

    try {
      if (telData.landlineCountryCode) {
        await this.selectLandlineTelephoneISD(telData.landlineCountryCode);
      }
    } catch (e) {
      console.log('⚠️ landline countryCode select failed:', e.message);
    }

    // Fill areaSTDCode: use dynamic DOM finder if static selectors fail
    try {
      if (telData.areaSTDCode) {
        try {
          // Try static selectors first with a shorter timeout
          await this.areaSTDCodeField.fill(String(telData.areaSTDCode), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
          console.log('✅ areaSTDCode filled using static selector');
        } catch (staticErr) {
          console.log('⚠️ Static areaSTDCode selector failed, searching DOM:', staticErr.message);
          // Use dynamic DOM finder to locate the field
          const dynamicSelector = await this.findAreaSTDCodeElement();
          if (dynamicSelector) {
            console.log(`📍 Using dynamic selector: ${dynamicSelector}`);
            const dynamicField = this.page.locator(dynamicSelector);
            await this.forceShowElement(dynamicSelector);
            await dynamicField.scrollIntoViewIfNeeded();
            await dynamicField.fill(String(telData.areaSTDCode), { timeout: 5000 });
            await this.page.keyboard.press('Tab');
            console.log('✅ areaSTDCode filled using dynamic selector');
          } else {
            console.log('ℹ️ areaSTDCode field not found in DOM; skipping');
          }
        }
      }
    } catch (e) {
      console.log('⚠️ areaSTDCode fill failed:', e.message);
    }

    try {
      if (telData.landline) {
        // only fill if field is present
        const landSel = '#tel_num';
        if (await this.exists(landSel)) {
          await this.landlineNumberField.fill(String(telData.landline));
          await this.page.keyboard.press('Tab');
        }
        else console.log('ℹ️ landline selector not present; skipping');
      }
    } catch (e) {
      console.log('⚠️ landline fill failed:', e.message);
    }

    try {
      if (telData.tinNumber) {
        const tinSel = '#tin_num, input[name="rvTinNo"]';
        if (await this.exists('#tin_num')) {
          await this.fillVisibleOrDom(
            '#tin_num',
            this.tinNumberField,
            telData.tinNumber,
            'Taxpayer identification number'
          );
        } else if (await this.exists('input[name="rvTinNo"]')) {
          await this.fillVisibleOrDom(
            'input[name="rvTinNo"]',
            this.page.locator('input[name="rvTinNo"]'),
            telData.tinNumber,
            'Taxpayer identification number'
          );
        } else {
          console.log(`ℹ️ TIN selector not present (${tinSel}); skipping`);
        }
      }
    } catch (e) {
      console.log('⚠️ tinNumber fill failed:', e.message);
    }

    try {
      if (telData.email) {
        const emailSel = '#email_id, #email_id2';
        // Check if field exists and is not readonly before attempting fill
        const emailField = this.page.locator(emailSel);
        const isReadonly = await this.page.evaluate((sel) => {
          const el = document.querySelector(sel);
          return el && el.readOnly;
        }, emailSel);
        if (!isReadonly) {
          await emailField.fill(String(telData.email), { timeout: 5000 });
        } else {
          console.log('ℹ️ emailId field is readonly; skipping');
        }
      }
    } catch (e) {
      console.log('⚠️ emailId fill failed:', e.message);
    }
  }

  async fillAadhaarAndParentDetails(detailsData) {
    if (!detailsData) return;

    const aadhaarFirstEight = String(detailsData.aadhaarFirstEight || '').trim();
    const aadhaarLastFour = String(detailsData.aadhaarLastFour || '').trim();
    const hasAnyAadhaarDigits = Boolean(aadhaarFirstEight || aadhaarLastFour);

    if (aadhaarLastFour) {
      await this.fillVisibleOrDom(
        '#aadhaarNo_2',
        this.aadhaarLastFourField,
        aadhaarLastFour.slice(-4),
        'Aadhaar last four digits'
      );
    }

    if (hasAnyAadhaarDigits && detailsData.aadhaarName) {
      await this.fillVisibleOrDom(
        '#rvNameAadhaar_id',
        this.aadhaarNameField,
        detailsData.aadhaarName,
        'Aadhaar name'
      );
    } else if (!hasAnyAadhaarDigits && detailsData.aadhaarName) {
      console.log('ℹ️ Aadhaar split fields are blank; skipping Name as per Aadhaar');
    }

    if (detailsData.gender) {
      await this.selectSelect2Option('#select2-gender-container', detailsData.gender, 'Gender');
    }

    const singleParentFlag = String(detailsData.singleParentFlag || '').trim().toUpperCase();
    const singleParentSelection = String(detailsData.singleParentNameSelection || '')
      .trim()
      .toUpperCase();
    const parentNameOnCard = String(detailsData.parentNameOnCard || '').trim().toUpperCase();

    if (singleParentFlag === 'Y' || singleParentFlag === 'YES') {
      await this.setRadioValue('#single_parent_yes', 'Single parent flag');

      if (singleParentSelection.includes('MOTHER')) {
        await this.setRadioValue('#single_parent_mother', 'Single parent name');
        await this.fillIfEditable(this.motherFirstNameField, detailsData.mother?.firstName);
        await this.fillIfEditable(this.motherMiddleNameField, detailsData.mother?.middleName);
        await this.fillIfEditable(this.motherLastNameField, detailsData.mother?.lastName);
      } else {
        await this.setRadioValue('#single_parent_father', 'Single parent name');
        await this.fillIfEditable(this.fatherFirstNameField, detailsData.father?.firstName);
        await this.fillIfEditable(this.fatherMiddleNameField, detailsData.father?.middleName);
        await this.fillIfEditable(this.fatherLastNameField, detailsData.father?.lastName);
      }

      return;
    }

    await this.setRadioValue('#single_parent_no', 'Single parent flag');
    await this.fillIfEditable(this.fatherFirstNameField, detailsData.father?.firstName);
    await this.fillIfEditable(this.fatherMiddleNameField, detailsData.father?.middleName);
    await this.fillIfEditable(this.fatherLastNameField, detailsData.father?.lastName);
    await this.fillIfEditable(this.motherFirstNameField, detailsData.mother?.firstName);
    await this.fillIfEditable(this.motherMiddleNameField, detailsData.mother?.middleName);
    await this.fillIfEditable(this.motherLastNameField, detailsData.mother?.lastName);

    if (parentNameOnCard.includes('MOTHER')) {
      await this.setRadioValue('#parent_mother', 'Parent name on PAN card');
    } else if (parentNameOnCard.includes('FATHER')) {
      await this.setRadioValue('#parent_father', 'Parent name on PAN card');
    }
  }

  async selectCommunicationAddressType(value) {
    if (!value) return;

    const communicationOptionsPresent =
      (await this.addCommResidenceRadio.count().catch(() => 0)) > 0 ||
      (await this.addCommOfficeRadio.count().catch(() => 0)) > 0 ||
      (await this.addCommRaRadio.count().catch(() => 0)) > 0;

    if (!communicationOptionsPresent) {
      console.log('ℹ️ Communication address selector not present on this flow; skipping selection.');
      return;
    }

    const normalizedValue = String(value).trim().toUpperCase();
    if (normalizedValue.includes('OFFICE')) {
      await this.setRadioValue('#add_comm_ofc', 'Communication address type');
      return;
    }
    if (normalizedValue.includes('REPRESENTATIVE') || normalizedValue === 'RA') {
      await this.setRadioValue('#add_comm_ra', 'Communication address type');
      return;
    }
    await this.setRadioValue('#add_comm', 'Communication address type');
  }

  async fillResidenceAddress(addressData) {
    if (!addressData) return;

    await this.forceShowElement('#rFlat, input[name="rvResaddFlat"]');
    await this.fillIfEditable(this.resAddr1Field, addressData.addr1);
    await this.fillIfEditable(this.resAddr2Field, addressData.addr2);
    await this.fillIfEditable(this.resAddr3Field, addressData.addr3);
    await this.fillIfEditable(this.resAddr4Field, addressData.addr4);
    await this.fillIfEditable(this.resTownField, addressData.town);

    const countryText = String(addressData.country || '').trim();
    const isIndiaCountry = countryText.toUpperCase() === 'INDIA';

    if (countryText) {
      await this.selectSelect2Option('#select2-country_name-container', countryText, 'Residence country');
    }

    if (addressData.state) {
      await this.selectSelect2Option('#select2-state-container', addressData.state, 'Residence state');
    }

    if (addressData.pincode) {
      await this.fillVisibleOrDom(
        '#res_pin_code, input[name="rvResaddPin"]',
        this.resPincodeField,
        String(addressData.pincode),
        'Residence pincode'
      );
    }

    if (!isIndiaCountry && addressData.zipCode) {
      await this.fillVisibleOrDom(
        '#res_zip_code, input[name="rvResaddZip"]',
        this.resZipCodeField,
        String(addressData.zipCode),
        'Residence zip code'
      );
    }
  }

  async fillIndividualResidencyAndTaxDetails(detailsData) {
    if (!detailsData) return;

    const residentialStatus = String(detailsData.residentialStatus || '').trim().toUpperCase();
    if (residentialStatus.includes('NON-RESIDENT') || residentialStatus === 'NON RESIDENT') {
      await this.setRadioValue('#residential_status_n', 'Residential status');
    } else if (residentialStatus.includes('NOT ORDINARILY')) {
      await this.setRadioValue('#residential_status_o', 'Residential status');
    } else if (residentialStatus) {
      await this.setRadioValue('#residential_status_r', 'Residential status');
    }

    if (detailsData.passportNumber) {
      await this.passportNumberField.fill(String(detailsData.passportNumber), { timeout: 5000 });
      await this.page.keyboard.press('Tab').catch(() => {});
    }

    if (detailsData.taxpayerIdentificationNumber) {
      await this.tinNumberField.fill(String(detailsData.taxpayerIdentificationNumber), {
        timeout: 5000,
      });
      await this.page.keyboard.press('Tab').catch(() => {});
    }
  }

  async selectRepresentativeAssessee(flagValue) {
    const normalizedValue = String(flagValue ?? '').trim().toUpperCase();
    if (!normalizedValue) return;

    if (['Y', 'YES', 'TRUE'].includes(normalizedValue)) {
      await this.setRadioValue('#rep_ase_yes', 'Representative assessee flag');
      return;
    }

    if (['N', 'NO', 'FALSE'].includes(normalizedValue)) {
      await this.setRadioValue('#rep_ase_no', 'Representative assessee flag');
    }
  }

  async prepareRepresentativeAuthorityIdentifier(raData) {
    const hasRepresentativeData = !!(
      raData && (
        raData.pan ||
        raData.aadhaar ||
        raData.lastName ||
        raData.firstName ||
        raData.middleName ||
        (raData.address && Object.values(raData.address).some((value) => !!String(value || '').trim())) ||
        (raData.telephone && Object.values(raData.telephone).some((value) => !!String(value || '').trim())) ||
        raData.proofOfIdentity ||
        raData.proofOfAddress
      )
    );

    const panValue = String(raData?.pan || '').trim();
    const aadhaarValue = String(raData?.aadhaar || '').trim();
    const chooseValue = String(raData?.choose || '').trim().toUpperCase();
    let selectedIdentifierType = null;

    if (chooseValue.includes('AADHAAR')) {
      selectedIdentifierType = 'aadhaar';
    } else if (chooseValue.includes('PAN')) {
      selectedIdentifierType = 'pan';
    } else if (panValue) {
      selectedIdentifierType = 'pan';
    } else if (aadhaarValue) {
      selectedIdentifierType = 'aadhaar';
    }

    if (hasRepresentativeData) {
      try {
        console.log('ℹ️ RA pre-step: preparing Representative Assessee section');
        const repYes = this.page.locator('#rep_ase_yes').first();
        const repAlreadySelected = await repYes.isChecked().catch(() => false);
        console.log(`ℹ️ RA pre-step: rep_ase_yes checked=${repAlreadySelected}`);
        if (!repAlreadySelected) {
          console.log('ℹ️ RA pre-step: enabling Representative Assessee via DOM state change');
          await this.page.evaluate(() => {
            const yes = document.querySelector('#rep_ase_yes');
            const no = document.querySelector('#rep_ase_no');
            const hideRA = document.getElementById('hideRA');
            if (no instanceof HTMLInputElement) {
              no.checked = false;
            }
            if (!(yes instanceof HTMLInputElement)) {
              return;
            }
            yes.checked = true;
            if (typeof window.$ === 'function') {
              try {
                window.$(yes).prop('checked', true).trigger('change');
              } catch (_) {}
            }
            if (hideRA) {
              hideRA.style.display = 'block';
            }
            yes.dispatchEvent(new Event('input', { bubbles: true }));
            yes.dispatchEvent(new Event('change', { bubbles: true }));
          });
          await this.page.waitForTimeout(500);
        }
      } catch (e) {
        console.log('⚠️ Representative Assessee selection failed:', e.message);
      }
    }

    const selectIdentifierRadio = async (type) => {
      const selector = type === 'aadhaar' ? '#ra_aadhaar_Id' : '#ra_pan_Id';
      const otherSelector = type === 'aadhaar' ? '#ra_pan_Id' : '#ra_aadhaar_Id';
      console.log(`ℹ️ RA identifier radio requested from Choose?: ${chooseValue || '<blank>'} -> ${type}`);
      try {
        await this.page.evaluate(({ currentSelector, alternateSelector, requestedType }) => {
          const current = document.querySelector(currentSelector);
          const alternate = document.querySelector(alternateSelector);
          if (alternate instanceof HTMLInputElement) {
            alternate.checked = false;
          }
          if (!(current instanceof HTMLInputElement)) {
            return false;
          }

          current.checked = true;
          try { current.removeAttribute('disabled'); } catch (_) {}
          try { current.removeAttribute('readonly'); } catch (_) {}

          if (typeof window.$ === 'function') {
            try {
              window.$(current).prop('checked', true).trigger('change');
            } catch (_) {}
          }

          current.dispatchEvent(new MouseEvent('click', { bubbles: true }));
          current.dispatchEvent(new Event('input', { bubbles: true }));
          current.dispatchEvent(new Event('change', { bubbles: true }));

          if (typeof window.toggleFields === 'function') {
            try {
              window.toggleFields();
            } catch (_) {}
          } else {
            const panBlock = document.getElementById('hideRaPan');
            const aadhaarBlock = document.getElementById('hideRaAadhaar');
            const panInput = document.getElementById('representativePan_Id');
            const aadhaarInput = document.getElementById('representativeAadhaar_Id');
            if (requestedType === 'aadhaar') {
              if (panBlock) panBlock.style.display = 'none';
              if (aadhaarBlock) aadhaarBlock.style.display = 'block';
              if (panInput instanceof HTMLInputElement) panInput.value = '';
            } else {
              if (panBlock) panBlock.style.display = 'block';
              if (aadhaarBlock) aadhaarBlock.style.display = 'none';
              if (aadhaarInput instanceof HTMLInputElement) aadhaarInput.value = '';
            }
          }

          return current.checked;
        }, { currentSelector: selector, alternateSelector: otherSelector, requestedType: type });

        await this.page.waitForFunction(({ expectedSelector, expectedType }) => {
          const expected = document.querySelector(expectedSelector);
          if (!(expected instanceof HTMLInputElement) || !expected.checked) {
            return false;
          }

          const panBlock = document.getElementById('hideRaPan');
          const aadhaarBlock = document.getElementById('hideRaAadhaar');
          const panVisible = panBlock ? window.getComputedStyle(panBlock).display !== 'none' : true;
          const aadhaarVisible = aadhaarBlock ? window.getComputedStyle(aadhaarBlock).display !== 'none' : true;

          if (expectedType === 'aadhaar') {
            return aadhaarVisible && !panVisible;
          }
          return panVisible && !aadhaarVisible;
        }, { expectedSelector: selector, expectedType: type }, { timeout: 3000 }).catch(() => {});

        const radioState = await this.page.evaluate(({ currentSelector }) => {
          const current = document.querySelector(currentSelector);
          const panBlock = document.getElementById('hideRaPan');
          const aadhaarBlock = document.getElementById('hideRaAadhaar');
          return {
            checked: current instanceof HTMLInputElement ? current.checked : false,
            panVisible: panBlock ? window.getComputedStyle(panBlock).display !== 'none' : null,
            aadhaarVisible: aadhaarBlock ? window.getComputedStyle(aadhaarBlock).display !== 'none' : null,
            url: window.location.href,
          };
        }, { currentSelector: selector }).catch(() => ({ checked: false, panVisible: null, aadhaarVisible: null, url: null }));
        console.log(`ℹ️ RA identifier radio selection from Choose?: ${chooseValue || '<blank>'} -> ${type} (checked=${radioState.checked}, panVisible=${radioState.panVisible}, aadhaarVisible=${radioState.aadhaarVisible}, url=${radioState.url || '<unknown>'})`);
        await this.page.waitForTimeout(300);
        return !!radioState.checked;
      } catch (e) {
        console.log(`⚠️ RA identifier radio selection failed for ${type}: ${e.message}`);
        return false;
      }
    };

    if (selectedIdentifierType === 'aadhaar') {
      await selectIdentifierRadio('aadhaar');
    } else if (selectedIdentifierType === 'pan') {
      await selectIdentifierRadio('pan');
    } else {
      console.log('ℹ️ No RA PAN or RA Aadhaar value provided in Excel; skipping identifier selection');
    }

    this.raIdentifierPreparation = {
      selectedIdentifierType,
      chooseValue,
      panValue,
      aadhaarValue,
    };

    return {
      hasRepresentativeData,
      panValue,
      aadhaarValue,
      chooseValue,
      selectedIdentifierType,
    };
  }

  async waitForRaProofDropdowns() {
    try {
      console.log('ℹ️ RA step: waiting for RA proof dropdowns');
      await this.page.waitForFunction(() => {
        const poi = document.querySelector('#ra_poiCode');
        const poa = document.querySelector('#ra_poaCode');
        const poiReady = poi instanceof HTMLSelectElement ? (poi.options || []).length > 1 : false;
        const poaReady = poa instanceof HTMLSelectElement ? (poa.options || []).length > 1 : false;
        return poiReady && poaReady;
      }, { timeout: 3000 }).catch(() => {});
      console.log('ℹ️ RA step: proof dropdowns ready');
    } catch (e) {
      console.log('⚠️ RA proof dropdown readiness check failed:', e.message);
    }
  }

  // ==================== REPRESENTATIVE AUTHORITY ====================
  async fillRepresentativeAuthority(raData) {
    const signature = [
      String(raData?.choose || '').trim().toUpperCase(),
      String(raData?.pan || '').trim(),
      String(raData?.aadhaar || '').trim(),
    ].join('|');

    let prepared = null;
    if (
      this.raIdentifierPreparation &&
      [
        this.raIdentifierPreparation.chooseValue || '',
        this.raIdentifierPreparation.panValue || '',
        this.raIdentifierPreparation.aadhaarValue || '',
      ].join('|') === signature
    ) {
      prepared = this.raIdentifierPreparation;
      console.log('ℹ️ RA step: reusing identifier selection prepared after telephone details');
    } else {
      prepared = await this.prepareRepresentativeAuthorityIdentifier(raData);
    }

    const { panValue, aadhaarValue, selectedIdentifierType } = prepared;
    const logRaProgress = (label, value) => {
      const renderedValue = value === undefined || value === null || value === ''
        ? '<blank>'
        : String(value);
      console.log(`ℹ️ RA progress -> ${label}: ${renderedValue}`);
    };

    const clearInactiveIdentifierField = async (type) => {
      const activeFieldSelector = type === 'aadhaar'
        ? '#representativeAadhaar_Id'
        : '#representativePan_Id';
      const inactiveFieldSelector = type === 'aadhaar'
        ? '#representativePan_Id'
        : '#representativeAadhaar_Id';

      await this.page.evaluate(({ activeSelector, inactiveSelector }) => {
        const active = document.querySelector(activeSelector);
        const inactive = document.querySelector(inactiveSelector);

        if (inactive instanceof HTMLInputElement) {
          inactive.value = '';
        }

        if (active instanceof HTMLInputElement) {
          try { active.removeAttribute('readonly'); } catch (_) {}
          try { active.removeAttribute('disabled'); } catch (_) {}
        }
      }, { activeSelector: activeFieldSelector, inactiveSelector: inactiveFieldSelector }).catch(() => {});
    };

    if (selectedIdentifierType === 'pan') {
      try {
        logRaProgress('PAN Number', panValue);
        await clearInactiveIdentifierField('pan');
        await this.page.waitForFunction(() => {
          const input = document.querySelector('#representativePan_Id');
          return !!input && !input.disabled;
        }, { timeout: 3000 }).catch(() => {});
        if (!panValue) {
          console.log('⚠️ Choose? requested PAN Number but RA_PAN is blank in Excel');
        }
        await this.raPANField.first().fill(panValue, { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      } catch (e) {
        console.log('⚠️ RA PAN fill failed:', e.message);
      }
    } else if (selectedIdentifierType === 'aadhaar') {
      try {
        logRaProgress('Aadhaar Number', aadhaarValue);
        await clearInactiveIdentifierField('aadhaar');
        await this.page.waitForFunction(() => {
          const input = document.querySelector('#representativeAadhaar_Id');
          return !!input && !input.disabled;
        }, { timeout: 3000 }).catch(() => {});
        if (!aadhaarValue) {
          console.log('⚠️ Choose? requested Aadhaar Number but RA_Aadhaar is blank in Excel');
        }
        await this.raAadhaarField.first().fill(aadhaarValue, { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      } catch (e) {
        console.log('⚠️ RA Aadhaar fill failed:', e.message);
      }
    } else {
      console.log('ℹ️ No RA PAN or RA Aadhaar value provided in Excel; skipping identifier fill');
    }

    if (raData.firstName) {
      try {
        logRaProgress('First Name', raData.firstName);
        const skip = await this.page.evaluate(() => {
          const el = document.querySelector('#representativeFirstName_Id, #ra_first_name');
          return !el || el.hasAttribute('disabled') || el.disabled || el.readOnly;
        });
        if (skip) {
          console.log('ℹ️ RA FirstName field is disabled/readonly; skipping');
        } else {
          await this.raFirstNameField.fill(String(raData.firstName), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        }
      } catch (e) {
        console.log('⚠️ RA FirstName fill failed:', e.message);
      }
    }
    
    if (raData.middleName) {
      try {
        logRaProgress('Middle Name', raData.middleName);
        const skip = await this.page.evaluate(() => {
          const el = document.querySelector('#representativeMiddleName_Id, #ra_middle_name');
          return !el || el.hasAttribute('disabled') || el.disabled || el.readOnly;
        });
        if (skip) {
          console.log('ℹ️ RA MiddleName field is disabled/readonly; skipping');
        } else {
          await this.raMiddleNameField.fill(String(raData.middleName), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        }
      } catch (e) {
        console.log('⚠️ RA MiddleName fill failed:', e.message);
      }
    }

    if (raData.lastName) {
      try {
        logRaProgress('Last Name', raData.lastName);
        await this.raLastNameField.fill(String(raData.lastName), { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      } catch (e) {
        console.log('⚠️ RA LastName fill failed:', e.message);
      }
    }
    
    if (raData.address) {
      if (raData.address.addr1) {
        try {
          logRaProgress('Address Flat/Block', raData.address.addr1);
          await this.raAddr1Field.fill(String(raData.address.addr1), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Addr1 fill failed:', e.message);
        }
      }
      if (raData.address.addr2) {
        try {
          logRaProgress('Address Building', raData.address.addr2);
          await this.raAddr2Field.fill(String(raData.address.addr2), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Addr2 fill failed:', e.message);
        }
      }
      if (raData.address.addr3) {
        try {
          logRaProgress('Address Road/Post Office', raData.address.addr3);
          await this.raAddr3Field.fill(String(raData.address.addr3), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Addr3 fill failed:', e.message);
        }
      }
      if (raData.address.addr4) {
        try {
          logRaProgress('Address Area', raData.address.addr4);
          await this.raAddr4Field.fill(String(raData.address.addr4), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Addr4 fill failed:', e.message);
        }
      }
      if (raData.address.town) {
        try {
          logRaProgress('Town/City/District', raData.address.town);
          await this.raTownField.fill(String(raData.address.town), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Town fill failed:', e.message);
        }
      }
      // Authorized Representative Country/Region (RA): use the Excel text
      // as the primary match (for example "INDIA (91)"), then fall back
      // to the stripped country name if the dropdown stores only the name.
      {
        const rawCountryText = String(raData.address.country || 'INDIA').trim();
        const fallbackCountryText = rawCountryText.replace(/\s*\([^)]*\)\s*$/, '').trim() || 'INDIA';
        try {
          logRaProgress('Country/Region', rawCountryText);
          const success = await this.page.evaluate(({ preferredText, fallbackText }) => {
            // Try to find the hidden <select> backing the RA Country/Region
            // Select2, using a case-insensitive search on id/name.
            const allSelects = Array.from(document.querySelectorAll('select'));
            const select = allSelects.find(sel => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('racountry') || name.includes('racountry');
            });

            if (!select) return false;

            const options = Array.from(select.options || []);
            const wanted = [preferredText, fallbackText]
              .map(value => String(value || '').trim().toUpperCase())
              .filter(Boolean);
            const match = options.find(opt => {
              const optionText = (opt.textContent || '').trim().toUpperCase();
              return wanted.some(target => optionText === target || optionText.includes(target) || target.includes(optionText));
            });
            if (!match) return false;

            select.value = match.value;
            // Trigger change event so Select2 updates its displayed value
            const evt = new Event('change', { bubbles: true });
            select.dispatchEvent(evt);
            return true;
          }, { preferredText: rawCountryText, fallbackText: fallbackCountryText });

          if (!success) {
            console.log('ℹ️ RA Country select: no option matched for text:', rawCountryText);
          }
        } catch (eSelect) {
          console.log('⚠️ RA Country selection encountered error:', eSelect.message);
        }
      }
      if (raData.address.state) {
        const stateText = String(raData.address.state).trim();
        try {
          logRaProgress('State/Union Territory', stateText);
          // Give the RA State dropdown a moment to populate after
          // RA Country/Region is selected.
          await this.page.waitForTimeout(1000);

          // Prefer a direct selectOption on the underlying RA state
          // <select>, mirroring the behaviour that worked in the
          // legacy AOP_Negative.spec.js.
          const stateSelector = '#ra_address_StateCode_Id, select[name="rvRaState"], select[name="ra_address_StateCode_Id"]';
          const stateDropdown = this.page.locator(stateSelector).first();

          let selected = false;
          try {
            await stateDropdown.selectOption({ label: stateText });
            selected = true;
          } catch (_) {
            // Fallback to selecting by value
            try {
              await stateDropdown.selectOption(stateText);
              selected = true;
            } catch (_) {
              selected = false;
            }
          }

          // As a final fallback, use a DOM-eval approach to set the
          // value and dispatch change, but keep logging minimal so
          // tests are not noisy when the state is already correct.
          if (!selected) {
            await this.page.evaluate((targetText) => {
              const allSelects = Array.from(document.querySelectorAll('select'));
              const select = allSelects.find(sel => {
                const id = (sel.id || '').toLowerCase();
                const name = (sel.name || '').toLowerCase();
                return id.includes('ra_address_statecode_id') || id.includes('rastate') || name.includes('rastate');
              });
              if (!select) return;

              const options = Array.from(select.options || []);
              const upper = targetText.toUpperCase();
              const prefix = upper.slice(0, 6);
              const match = options.find(opt => (opt.textContent || '').trim().toUpperCase().includes(upper))
                || (prefix.length >= 4 && options.find(opt => (opt.textContent || '').trim().toUpperCase().startsWith(prefix)));
              if (!match) return;

              select.value = match.value;
              const evt = new Event('change', { bubbles: true });
              select.dispatchEvent(evt);
            }, stateText).catch(e => {
              console.log('⚠️ RA State fallback selection encountered error:', e.message);
            });
          }
        } catch (eSelect) {
          console.log('⚠️ RA State selection encountered error:', eSelect.message);
        }
      }
      if (raData.address.pincode) {
        try {
          const pincodeValue = String(raData.address.pincode).trim();
          logRaProgress('Pin Code', pincodeValue);
          await this.forceShowElement('#ra_address_Pincode_Id, #ra_pincode');
          await this.page.waitForFunction(() => {
            const el = document.querySelector('#ra_address_Pincode_Id, #ra_pincode');
            return !!el && !(el.disabled || el.readOnly || el.hasAttribute('disabled') || el.hasAttribute('readonly'));
          }, { timeout: 5000 }).catch(() => {});

          await this.raPincodeField.first().fill(pincodeValue, { timeout: 5000 });
          await this.page.keyboard.press('Tab');
          await this.page.waitForTimeout(250);

          const pincodeApplied = await this.page.evaluate((expectedValue) => {
            const el = document.querySelector('#ra_address_Pincode_Id, #ra_pincode');
            if (!(el instanceof HTMLInputElement)) return false;
            return el.value.trim() === String(expectedValue || '').trim();
          }, pincodeValue).catch(() => false);

          if (!pincodeApplied) {
            await this.page.evaluate((value) => {
              const el = document.querySelector('#ra_address_Pincode_Id, #ra_pincode');
              if (!(el instanceof HTMLInputElement)) return;
              try { el.removeAttribute('readonly'); } catch (_) {}
              try { el.removeAttribute('disabled'); } catch (_) {}
              el.focus();
              el.value = String(value || '');
              el.dispatchEvent(new Event('input', { bubbles: true }));
              el.dispatchEvent(new Event('change', { bubbles: true }));
              el.dispatchEvent(new Event('blur', { bubbles: true }));
            }, pincodeValue).catch(() => {});
            await this.page.waitForTimeout(250);
          }
        } catch (e) {
          console.log('⚠️ RA Pincode fill failed:', e.message);
        }
      }

      if (raData.address.zipCode) {
        try {
          logRaProgress('Zip Code', raData.address.zipCode);
          await this.raZipCodeField.first().fill(String(raData.address.zipCode), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Zip Code fill failed:', e.message);
        }
      }
    }

    if (raData.telephone) {
      if (raData.telephone.countryCode) {
        const ccText = String(raData.telephone.countryCode).trim();
        try {
          logRaProgress('Telephone Country Code', ccText);
          // Prefer direct manipulation of the hidden <select> backing the
          // RA telephone ISD Select2 widget, similar to RA Country/State.
          const success = await this.page.evaluate((targetText) => {
            const allSelects = Array.from(document.querySelectorAll('select'));
            const select = allSelects.find(sel => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('ra_isd_code') || name.includes('rvaisdcode');
            });
            if (!select) return false;

            const upper = targetText.toUpperCase();
            const options = Array.from(select.options || []);
            const match = options.find(opt => (opt.textContent || '').trim().toUpperCase().includes(upper));
            if (!match) return false;

            select.value = match.value;
            const evt = new Event('change', { bubbles: true });
            select.dispatchEvent(evt);
            return true;
          }, ccText);

          if (!success) {
            console.log('⚠️ RA Telephone ISD select could not find option with text:', ccText);
          } else {
            await this.page.waitForTimeout(1000);
          }
        } catch (e) {
          console.log('⚠️ RA Telephone CountryCode selection encountered error:', e.message);
        }
      }

      if (raData.telephone.mobile) {
        try {
          logRaProgress('Mobile Number', raData.telephone.mobile);
          await this.raMobileField.fill(String(raData.telephone.mobile), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Mobile fill failed:', e.message);
        }
      }

      if (raData.telephone.areaSTDCode) {
        try {
          logRaProgress('Area / STD Code', raData.telephone.areaSTDCode);
          await this.raAreaSTDCodeField.fill(String(raData.telephone.areaSTDCode), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA areaSTDCode fill failed:', e.message);
        }
      }

      if (raData.telephone.landline) {
        try {
          logRaProgress('Landline Number', raData.telephone.landline);
          await this.raLandlineField.fill(String(raData.telephone.landline), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Landline fill failed:', e.message);
        }
      }

      if (raData.telephone.email) {
        try {
          logRaProgress('Email ID', raData.telephone.email);
          await this.raEmailField.fill(String(raData.telephone.email), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Email fill failed:', e.message);
        }
      }
    }

    // RA Proof of Identity and Proof of Address (Select2 dropdowns)
    if (raData.proofOfIdentity) {
      logRaProgress('Proof of identity', raData.proofOfIdentity);
      await this.waitForRaProofDropdowns();
      await this.selectProofDropdown('ra_poiCode', String(raData.proofOfIdentity)).catch(e => {
        console.log('⚠️ RA Proof of Identity selection failed:', e.message);
      });
    }
    if (raData.proofOfAddress) {
      logRaProgress('Proof of address', raData.proofOfAddress);
      await this.waitForRaProofDropdowns();
      await this.selectProofDropdown('ra_poaCode', String(raData.proofOfAddress)).catch(e => {
        console.log('⚠️ RA Proof of Address selection failed:', e.message);
      });
    }
  }

  // ==================== AO CODE & DOCUMENT DETAILS ====================
  // Generic Select2 / native select option setter — tries Playwright selectOption
  // (which works even on aria-hidden selects) first, then falls back to DOM eval.
  async selectProofDropdown(selectId, optionText) {
    if (!optionText) return;
    const text = String(optionText).trim();
    const normalize = (value) =>
      String(value || '')
        .toUpperCase()
        .replace(/[^A-Z0-9]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim();
    const resolveSemanticFallback = (requestedText, availableOptions, currentSelectId) => {
      const normalizedRequested = normalize(requestedText);
      const normalizedOptions = availableOptions.map((option) => ({
        raw: String(option || '').trim(),
        normalized: normalize(option),
      }));

      const findByIncludes = (needle) =>
        normalizedOptions.find((option) => option.normalized.includes(normalize(needle)));

      if (currentSelectId === 'ra_poiCode') {
        if (
          normalizedRequested.includes('SIGNED BY A MUNICIPAL COUNCILLOR') ||
          normalizedRequested.includes('SIGNED BY A MEMBER OF PARLIAMENT') ||
          normalizedRequested.includes('SIGNED BY A MEMBER OF LEGISLATIVE ASSEMBLY') ||
          normalizedRequested.includes('SIGNED BY A GAZETTED OFFICER') ||
          normalizedRequested.includes('DRIVING LICENSE') ||
          normalizedRequested.includes('AADHAAR')
        ) {
          return (
            findByIncludes('ESTABLISHING IDENTITY OF SUCH PERSON') ||
            findByIncludes('CERTIFICATE OF REGISTRATION NUMBER ISSUED BY ANY OTHER COMPETENT AUTHORITY') ||
            null
          );
        }
      }

      if (currentSelectId === 'ra_poaCode') {
        if (
          normalizedRequested.includes('BANK ACCOUNT STATEMENT') ||
          normalizedRequested.includes('PASSBOOK') ||
          normalizedRequested.includes('CREDIT CARD STATEMENT') ||
          normalizedRequested.includes('LANDLINE TELEPHONE BILL') ||
          normalizedRequested.includes('ADDRESS SIGNED BY') ||
          normalizedRequested.includes('AADHAAR')
        ) {
          return (
            findByIncludes('ESTABLISHING ADDRESS OF SUCH PERSON') ||
            findByIncludes('CERTIFICATE OF REGISTRATION NUMBER ISSUED BY ANY OTHER COMPETENT AUTHORITY') ||
            null
          );
        }
      }

      return null;
    };
    const scoreOption = (candidateText, targetText) => {
      const candidate = normalize(candidateText);
      const target = normalize(targetText);
      if (!candidate || !target) return 0;
      if (candidate === target) return 1000;
      if (candidate.includes(target) || target.includes(candidate)) return 900;

      const candidateWords = new Set(candidate.split(' ').filter(Boolean));
      const targetWords = target.split(' ').filter(Boolean);
      if (!candidateWords.size || !targetWords.length) return 0;

      let matched = 0;
      for (const word of targetWords) {
        if (candidateWords.has(word)) matched += 1;
      }

      return matched;
    };
    const hasMeaningfulSelection = async () => {
      return this.page.evaluate((id) => {
        const sel = document.getElementById(id);
        if (!sel) return null;
        const option = sel.options[sel.selectedIndex];
        if (!option) return null;
        const selectedText = String(option.textContent || '').trim();
        if (!selectedText) return null;
        if (/^[-\s]*select[-\s]*$/i.test(selectedText.replace(/_/g, ' '))) {
          return null;
        }
        return selectedText;
      }, selectId).catch(() => null);
    };

    try {
      const loc = this.page.locator(`select#${selectId}`);
      // Try by label text first (Playwright handles partial substring via regex)
      try {
        await loc.selectOption({ label: text }, { timeout: 3000 });
        await this.page.waitForTimeout(300);
        return;
      } catch (_) {}
      // Fallback: DOM eval with partial text match
      const success = await this.page.evaluate(({ id, targetText }) => {
        const normalizeInner = (value) =>
          String(value || '')
            .toUpperCase()
            .replace(/[^A-Z0-9]+/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
        const resolveSemanticFallbackInner = (requestedText, options, currentSelectId) => {
          const normalizedRequested = normalizeInner(requestedText);
          const normalizedOptions = options.map((option) => ({
            node: option,
            text: normalizeInner(option.textContent || ''),
          }));

          const findByIncludes = (needle) =>
            normalizedOptions.find((option) => option.text.includes(normalizeInner(needle)));

          if (currentSelectId === 'ra_poiCode') {
            if (
              normalizedRequested.includes('SIGNED BY A MUNICIPAL COUNCILLOR') ||
              normalizedRequested.includes('SIGNED BY A MEMBER OF PARLIAMENT') ||
              normalizedRequested.includes('SIGNED BY A MEMBER OF LEGISLATIVE ASSEMBLY') ||
              normalizedRequested.includes('SIGNED BY A GAZETTED OFFICER') ||
              normalizedRequested.includes('DRIVING LICENSE') ||
              normalizedRequested.includes('AADHAAR')
            ) {
              return (
                findByIncludes('ESTABLISHING IDENTITY OF SUCH PERSON') ||
                findByIncludes('CERTIFICATE OF REGISTRATION NUMBER ISSUED BY ANY OTHER COMPETENT AUTHORITY') ||
                null
              );
            }
          }

          if (currentSelectId === 'ra_poaCode') {
            if (
              normalizedRequested.includes('BANK ACCOUNT STATEMENT') ||
              normalizedRequested.includes('PASSBOOK') ||
              normalizedRequested.includes('CREDIT CARD STATEMENT') ||
              normalizedRequested.includes('LANDLINE TELEPHONE BILL') ||
              normalizedRequested.includes('ADDRESS SIGNED BY') ||
              normalizedRequested.includes('AADHAAR')
            ) {
              return (
                findByIncludes('ESTABLISHING ADDRESS OF SUCH PERSON') ||
                findByIncludes('CERTIFICATE OF REGISTRATION NUMBER ISSUED BY ANY OTHER COMPETENT AUTHORITY') ||
                null
              );
            }
          }

          return null;
        };
        const scoreInner = (candidateText, requestedText) => {
          const candidate = normalizeInner(candidateText);
          const target = normalizeInner(requestedText);
          if (!candidate || !target) return 0;
          if (candidate === target) return 1000;
          if (candidate.includes(target) || target.includes(candidate)) return 900;

          const candidateWords = new Set(candidate.split(' ').filter(Boolean));
          const targetWords = target.split(' ').filter(Boolean);
          let matched = 0;
          for (const word of targetWords) {
            if (candidateWords.has(word)) matched += 1;
          }
          return matched;
        };

        const sel = document.getElementById(id);
        if (!sel) return false;
        const options = Array.from(sel.options || []);
        const semanticMatch = resolveSemanticFallbackInner(targetText, options, id);
        if (semanticMatch && semanticMatch.node) {
          sel.value = semanticMatch.node.value;
          const evt = new Event('change', { bubbles: true });
          sel.dispatchEvent(evt);
          return true;
        }
        let bestScore = 0;
        let match = null;
        for (const opt of options) {
          const currentScore = scoreInner(opt.textContent || '', targetText);
          if (currentScore > bestScore) {
            bestScore = currentScore;
            match = opt;
          }
        }
        if (!match || bestScore < 2) return false;
        if (!match) return false;
        sel.value = match.value;
        const evt = new Event('change', { bubbles: true });
        sel.dispatchEvent(evt);
        return true;
      }, { id: selectId, targetText: text });
      if (!success) {
        const optionTexts = await this.page.evaluate((id) => {
          const sel = document.getElementById(id);
          return sel ? Array.from(sel.options || []).map((opt) => (opt.textContent || '').trim()) : [];
        }, selectId).catch(() => []);
        const semanticFallback = resolveSemanticFallback(text, optionTexts, selectId);
        if (semanticFallback && semanticFallback.raw) {
          await loc.selectOption({ label: semanticFallback.raw }, { timeout: 3000 }).catch(() => {});
          await this.page.waitForTimeout(300);
          const selectedText = await hasMeaningfulSelection();
          if (selectedText) {
            return;
          }
          return;
        }
        console.log(`⚠️ selectProofDropdown: no option matched "${text}" in select#${selectId}`);
      } else {
        await this.page.waitForTimeout(300);
        const selectedText = await hasMeaningfulSelection();
        if (selectedText) {
          const renderedText = await this.page
            .locator(`#select2-${selectId}-container`)
            .textContent()
            .catch(() => null);
          if (
            renderedText &&
            String(renderedText).trim() &&
            !String(renderedText).trim().toUpperCase().includes(text.toUpperCase()) &&
            !String(renderedText).trim().toUpperCase().includes(String(selectedText).trim().toUpperCase())
          ) {
            console.log(
              `ℹ️ selectProofDropdown accepted underlying selection for #${selectId}: ${selectedText}`
            );
          }
          return;
        }
        const renderedText = await this.page
          .locator(`#select2-${selectId}-container`)
          .textContent()
          .catch(() => null);
        if (
          renderedText &&
          !String(renderedText).trim().toUpperCase().includes(text.toUpperCase())
        ) {
          throw new Error(
            `Select2 container for #${selectId} did not reflect the selected value`
          );
        }
        return;
      }
    } catch (e) {
      console.log(`⚠️ selectProofDropdown native path for #${selectId} failed:`, e.message);
    }

    try {
      const container = this.page.locator(`#select2-${selectId}-container`).first();
      if ((await container.count()) > 0) {
        await container.click({ timeout: 5000 });
        const optionTexts = await this.page
          .locator('.select2-results__option')
          .evaluateAll((nodes) =>
            nodes
              .map((node) => (node.textContent || '').trim())
              .filter(Boolean)
          )
          .catch(() => []);

        let bestOptionText = null;
        let bestOptionScore = 0;
        for (const currentText of optionTexts) {
          const currentScore = scoreOption(currentText, text);
          if (currentScore > bestOptionScore) {
            bestOptionScore = currentScore;
            bestOptionText = currentText;
          }
        }

        if (!bestOptionText || bestOptionScore < 2) {
          console.log(
            `⚠️ selectProofDropdown: no visible Select2 option matched "${text}" for #${selectId}. Available options: ${optionTexts.join(' | ')}`
          );
          await this.page.keyboard.press('Escape').catch(() => {});
          return;
        }

        const option = this.page
          .locator('.select2-results__option')
          .filter({ hasText: bestOptionText })
          .first();
        await option.waitFor({ state: 'visible', timeout: 10000 });
        await option.click({ timeout: 5000 });
        await this.page.waitForTimeout(300);
      }
    } catch (e) {
      console.log(`⚠️ selectProofDropdown Select2 fallback for #${selectId} failed:`, e.message);
    }
  }

  async fillAOCodeDetails(aoData) {
    if (!aoData) return;
    try {
      if (aoData.areaCode) {
        await this.forceShowElement('#area_code, input[name="rvAreacode"]');
        await this.areaCodeField.fill(String(aoData.areaCode), { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      }
    } catch (e) { console.log('⚠️ areaCode fill failed:', e.message); }
    try {
      if (aoData.aoType) {
        await this.forceShowElement('#ao_type, input[name="rvAotype"]');
        await this.aoTypeDropdown.fill(String(aoData.aoType), { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      }
    } catch (e) { console.log('⚠️ aoType fill failed:', e.message); }
    try {
      if (aoData.rangeCode) {
        await this.forceShowElement('#range_code, input[name="rvRangecode"]');
        await this.rangeCodeField.fill(String(aoData.rangeCode), { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      }
    } catch (e) { console.log('⚠️ rangeCode fill failed:', e.message); }
    try {
      if (aoData.aoNumber) {
        await this.forceShowElement('#ao_num, input[name="rvAoCode"]');
        await this.aoNumberField.fill(String(aoData.aoNumber), { timeout: 5000 });
        await this.page.keyboard.press('Tab');
      }
    } catch (e) { console.log('⚠️ aoNumber fill failed:', e.message); }
  }

  async fillDocumentDetails(docData) {
    if (!docData) return;
    if (docData.poi) {
      await this.selectProofDropdown('poidCode', docData.poi);
      await this.page.waitForTimeout(300);
    }
    if (docData.poa) {
      await this.selectProofDropdown('poaCode', docData.poa);
      await this.page.waitForTimeout(300);
    }
    if (docData.pob) {
      await this.selectProofDropdown('proof_dob_code', docData.pob);
      await this.page.waitForTimeout(300);
    }
  }

  // ==================== 49AA-SPECIFIC HELPERS ====================
  async fillTinAndCitizenship(tinNumber, countryOfCitizenship) {
    try {
      if (tinNumber) {
        await this.tinNumberField.fill(String(tinNumber), { timeout: 5000 });
      }
    } catch (e) {
      console.log('⚠️ TIN number fill failed:', e.message);
    }

    if (!countryOfCitizenship) return;

    const countryText = String(countryOfCitizenship).trim();
    try {
      const dropdown = this.citizenshipCountryDropdown.first();
      const dropdownCount = await dropdown.count().catch(() => 0);
      if (!dropdownCount) {
        console.log('ℹ️ Country of Citizenship dropdown is not present in this 49AA flow; skipping legacy selection.');
        return;
      }

      let selected = false;
      try {
        await dropdown.selectOption({ label: countryText });
        selected = true;
      } catch (_) {
        try {
          await dropdown.selectOption(countryText);
          selected = true;
        } catch (_) {
          selected = false;
        }
      }

      if (!selected) {
        await this.page.evaluate((targetText) => {
          const sel = document.querySelector('#countryCitizenShip49AApath, select[name="countryCitizenShip49AApath"]');
          if (!sel) return;

          const options = Array.from(sel.options || []);
          const upper = targetText.toUpperCase();
          const match = options.find((opt) =>
            (opt.textContent || '').trim().toUpperCase().includes(upper)
          );
          if (!match) return;

          sel.value = match.value;
          const evt = new Event('change', { bubbles: true });
          sel.dispatchEvent(evt);
        }, countryText).catch((e) => {
          console.log('⚠️ Citizenship country fallback selection error:', e.message);
        });
      }
    } catch (eSelect) {
      console.log('⚠️ Citizenship country selection error:', eSelect.message);
    }
  }

  // ==================== FORM SUBMISSION ====================
  async submitForm() {
    // Ensure any cookie/permission banners that may intercept
    // pointer events are dismissed before clicking Submit.
    await this.dismissCookieBannerIfPresent();
    await this.submitButton.click({ force: true });
  }

  async captureFormErrors() {
    return new Promise((resolve) => {
      let error = null;
      
      const dialogHandler = async (dialog) => {
        error = dialog.message();
        console.log(`❌ ERROR CAPTURED: "${error}"`);
        await dialog.accept();
        this.page.removeListener('dialog', dialogHandler);
        resolve(error);
      };

      this.page.on('dialog', dialogHandler);

      // Timeout after 5 seconds if no dialog appears
      setTimeout(() => {
        this.page.removeListener('dialog', dialogHandler);
        resolve(null);
      }, 5000);
    });
  }

  // Capture inline validation messages displayed in the page (non-dialog)
  async captureInlineErrors(timeout = 1000) {
    // Wait briefly for inline errors to appear
    await this.page.waitForTimeout(timeout);

    const selectors = [
      '.error',
      '.err',
      '.field-error',
      '.validation-error',
      'span.error',
      'div.error',
      '.text-danger',
      '[role="alert"]',
      '.input-error',
      '.has-error .help-block'
    ];

    const messages = await this.page.evaluate((selectors) => {
      const texts = new Set();
      for (const sel of selectors) {
        try {
          const nodes = Array.from(document.querySelectorAll(sel));
          for (const n of nodes) {
            const style = window.getComputedStyle(n);
            if (style && style.display === 'none') continue;
            const text = (n.innerText || n.textContent || '').trim();
            // Skip if text is only asterisk, whitespace, or symbols
            if (text && text.length > 1 && !/^[\s*]+$/.test(text)) {
              texts.add(text);
            }
          }
        } catch (e) {
          // ignore selector errors
        }
      }

      // aria-invalid fields
      const invalidNodes = Array.from(document.querySelectorAll('[aria-invalid="true"]'));
      for (const n of invalidNodes) {
        // try to get associated message via aria-describedby
        const desc = n.getAttribute('aria-describedby');
        if (desc) {
          const el = document.getElementById(desc);
          if (el) {
            const t = (el.innerText || el.textContent || '').trim();
            if (t && t.length > 1 && !/^[\s*]+$/.test(t)) {
              texts.add(t);
            }
          }
        }
      }

      return Array.from(texts);
    }, selectors);

    if (messages && messages.length) {
      const joined = messages.join(' | ');
      console.log(`❌ INLINE ERRORS CAPTURED: "${joined}"`);
      return joined;
    }
    return null;
  }

  // ==================== UTILITY METHODS ====================
  async waitForPageLoad(timeout = 3000) {
    await this.page.waitForTimeout(timeout);
  }

  async getPageTitle() {
    return await this.page.title();
  }

  // Check whether a selector exists in the DOM (useful to avoid long Playwright waits)
  async exists(selector) {
    try {
      return await this.page.evaluate((sel) => !!document.querySelector(sel), selector);
    } catch (e) {
      return false;
    }
  }

  async selectTokenOption(option) {
    // Dismiss any overlays/banners that might intercept clicks
    await this.dismissCookieBannerIfPresent();

    if (option === 'new') {
      try {
        // Use a bounded timeout and force the click so we
        // do not hang the entire test when an overlay exists.
        await this.newTokenRadio.click({ force: true, timeout: 5000 });
      } catch (e) {
        console.log('⚠️ NewToken click failed, attempting JS fallback:', e.message);
        // Fallback: try clicking via DOM API
        try {
          await this.page.evaluate(() => {
            const el = document.querySelector('#NewToken');
            if (el instanceof HTMLInputElement || el instanceof HTMLButtonElement) {
              el.click();
            }
          });
        } catch (_) {}
        // For the NewToken button we cannot use isChecked(), so if both
        // the Playwright click and JS fallback failed above, just propagate
        // the original error.
        throw e;
      }
    } else if (option === 'existing') {
      try {
        await this.existingTokenRadio.check({ timeout: 5000 });
      } catch (e) {
        console.log('⚠️ Existing-token radio check failed, attempting JS fallback:', e.message);
        try {
          await this.page.evaluate(() => {
            const el = document.querySelector('input[type="radio"][value="0054261200"]');
            if (el instanceof HTMLInputElement) {
              el.click();
            }
          });
        } catch (_) {}
        const isChecked = await this.existingTokenRadio.isChecked().catch(() => false);
        if (!isChecked) throw e;
      }
    }
  }

  async submitTokenForm(submitButtonSelector = '#submitForm11') {
    await this.page.locator(submitButtonSelector).click();
  }

  async fillApplicantDetails(detailsData) {
    // Clear any overlays before interacting with applicant radios
    await this.dismissCookieBannerIfPresent();

    if (detailsData.eVerification) {
      const selector = '#eVerfication1';
      try {
        // First, check if the element exists at all to avoid long timeouts
        const exists = await this.exists(selector);
        if (exists) {
          // If it exists but is not yet checked, try a short, non-fatal check()
          const alreadyChecked = await this.eVerificationCheckbox.isChecked().catch(() => false);
          if (!alreadyChecked) {
            await this.eVerificationCheckbox.check({ timeout: 2000 }).catch(err => {
              console.log('⚠️ eVerification checkbox check failed (non-blocking):', err.message);
            });
          }
        } else {
          // As a fallback, attempt to set the checkbox via DOM if present
          await this.page.evaluate(() => {
            const el = document.querySelector('#eVerfication1');
            if (el instanceof HTMLInputElement) {
              el.checked = true;
            }
          }).catch(() => {});
        }
      } catch (e) {
        // Never fail the test because of this checkbox; just log and continue
        console.log('⚠️ eVerification handling failed (non-blocking):', e.message);
      }
    }

    const rawPhysicalPanValue = String(
      detailsData.physicalPanCardRequired ?? detailsData.epan ?? ''
    )
      .trim()
      .toUpperCase();
    const physicalPanRequired = ['N', 'NO', 'FALSE'].includes(rawPhysicalPanValue)
      ? 'N'
      : ['Y', 'YES', 'TRUE'].includes(rawPhysicalPanValue) || detailsData.epan
        ? 'Y'
        : '';

    if (physicalPanRequired) {
      const selector = physicalPanRequired === 'N' ? '#appli_epan_op1_n' : '#appli_epan_op1_y';
      const checkbox = physicalPanRequired === 'N' ? this.epanNoCheckbox : this.epanCheckbox;
      try {
        console.log(`ℹ️ Physical PAN Card required value: ${physicalPanRequired}`);
        const exists = await this.exists(selector);
        if (exists) {
          const alreadyChecked = await checkbox.isChecked().catch(() => false);
          if (!alreadyChecked) {
            await checkbox.check({ timeout: 2000 }).catch(err => {
              console.log('⚠️ Physical PAN checkbox check failed (non-blocking):', err.message);
            });
          }
        } else {
          await this.page.evaluate((targetSelector) => {
            const el = document.querySelector(targetSelector);
            if (el instanceof HTMLInputElement) {
              el.checked = true;
              el.dispatchEvent(new Event('click', { bubbles: true }));
              el.dispatchEvent(new Event('change', { bubbles: true }));
            }
          }, selector).catch(() => {});
        }
      } catch (e) {
        console.log('⚠️ Physical PAN handling failed (non-blocking):', e.message);
      }
    }

    const normalizedCategory = String(detailsData.category || '').trim().toUpperCase();
    const skipRegNumber = normalizedCategory === 'GOVERNMENT' || normalizedCategory === 'LOCAL AUTHORITY';

    if (skipRegNumber) {
      console.log(`ℹ️ regNumber skipped for category: ${detailsData.category}`);
    } else if (detailsData.regNumber) {
      try {
        await this.regNumberField.fill(String(detailsData.regNumber), { timeout: 5000 });
      } catch (e) {
        console.log('⚠️ regNumber fill failed:', e.message);
        throw e;
      }
    }
  }

  async fillContactAndOtherDetails(detailsData) {
    if (detailsData.incomeCheckbox) {
      const rawIncomeValue = String(detailsData.incomeCheckbox).trim();
      const normalizedIncomeValue = rawIncomeValue
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();

      const incomeSelectorMap = new Map([
        ['income from business / profession', '#buss'],
        ['income from house property', '#inc_house'],
        ['income from other sources', '#inc_other_sources'],
        ['capital gains', '#capital_gains'],
        ['no income', '#no_income'],
        ['true', '#no_income'],
        ['yes', '#no_income'],
        ['y', '#no_income'],
      ]);

      const targetSelector = incomeSelectorMap.get(normalizedIncomeValue);

      if (targetSelector) {
        try {
          await this.page.evaluate((selector) => {
            const selectors = [
              '#buss',
              '#inc_house',
              '#inc_other_sources',
              '#capital_gains',
              '#no_income',
            ];

            for (const currentSelector of selectors) {
              const element = document.querySelector(currentSelector);
              if (!(element instanceof HTMLInputElement)) continue;
              element.checked = false;
              element.dispatchEvent(new Event('click', { bubbles: true }));
              element.dispatchEvent(new Event('change', { bubbles: true }));
            }

            const targetElement = document.querySelector(selector);
            if (!(targetElement instanceof HTMLInputElement)) return;
            targetElement.disabled = false;
            targetElement.checked = true;
            targetElement.dispatchEvent(new Event('click', { bubbles: true }));
            targetElement.dispatchEvent(new Event('change', { bubbles: true }));
          }, targetSelector);

          await this.page.locator(targetSelector).check({ timeout: 5000 }).catch(() => {});
        } catch (e) {
          console.log('⚠️ income source selection failed:', e.message);
          throw e;
        }
      } else {
        console.log(`⚠️ Unknown income source value: ${rawIncomeValue}`);
      }
    }

    if (detailsData.addCommCheckbox === true) {
      try {
        await this.addCommCheckbox.check({ timeout: 5000 });
      } catch (e) {
        await this.page.evaluate(() => {
          const el = document.querySelector('#add_comm_ca');
          if (el instanceof HTMLInputElement) {
            el.checked = true;
          }
        });
      }
    }

    if (detailsData.communicationAddressType) {
      await this.selectCommunicationAddressType(detailsData.communicationAddressType);
    }
  }

  // Capture screenshot of the page
  async takeScreenshot(filename) {
    try {
      const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, -5);
      const screenshotName = `${filename}-${timestamp}.png`;
      const screenshotsDir = './test-results/Fullform/screenshots';

      const fs = require('fs');
      if (!fs.existsSync(screenshotsDir)) {
        fs.mkdirSync(screenshotsDir, { recursive: true });
      }

      // Use a shorter timeout to avoid long hangs when
      // fonts/resources take time to load; failures here
      // should not block the overall test execution.
      await this.page.screenshot({ path: `${screenshotsDir}/${screenshotName}`, timeout: 4000 }).catch(err => {
        console.log(`⚠️ Non-blocking screenshot failure (takeScreenshot): ${err.message}`);
      });
      console.log(`📸 Screenshot saved: ${screenshotName}`);
      return screenshotName;
    } catch (error) {
      console.log(`⚠️ Failed to take screenshot: ${error.message}`);
      return null;
    }
  }

  // Fill a field and check for dialog errors that appear after Tab (for validation)
  async fillFieldWithDialogCheck(locator, value, dialogCallback) {
    if (!value) return null;
    
    try {
      await locator.fill(String(value));
      await this.page.keyboard.press('Tab');
      
      // Wait briefly for any dialog to appear
      await this.page.waitForTimeout(800);
      
      // Dialog callback will be called by global handler if dialog appeared
      // Return true if dialog was captured
      return null;  // Dialog handler will capture it
    } catch (error) {
      return error.message;
    }
  }

  async fillDeclaration(declarationData) {
    if (declarationData.name) {
      const isDisabled = await this.page.evaluate(() => {
        const el = document.querySelector('#verifierName, input[name="verifierName"]');
        return !el || el.disabled || el.readOnly || el.hasAttribute('readonly') || el.hasAttribute('disabled');
      }).catch(() => true);
      if (isDisabled) {
        try {
          await this.page.evaluate((value) => {
            const el = document.querySelector('#verifierName, input[name="verifierName"]');
            if (!(el instanceof HTMLInputElement)) return;
            try { el.removeAttribute('readonly'); } catch (_) {}
            try { el.removeAttribute('disabled'); } catch (_) {}
            el.value = String(value || '');
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
            el.dispatchEvent(new Event('blur', { bubbles: true }));
          }, declarationData.name);
          await this.page.waitForTimeout(200);
        } catch (e) {
          console.log('⚠️ verifierName DOM fill failed:', e.message);
        }
      } else {
        await this.declarationNameField.fill(String(declarationData.name));
        await this.page.keyboard.press('Tab');
      }
    }
    if (declarationData.capacityVerifier) {
      try {
        await this.capacityVerifierDropdown.selectOption({ label: String(declarationData.capacityVerifier) }, { timeout: 3000 });
        await this.page.waitForTimeout(300);
      } catch (e) {
        // fallback: try partial DOM eval match
        await this.selectProofDropdown('capacityVerifier', String(declarationData.capacityVerifier)).catch(() => {});
        await this.page.waitForTimeout(300);
      }
    }
    // Fill Place (#verifierPlace) immediately after capacityVerifier — go directly
    // to this field without filling any intermediate fields first.
    if (declarationData.place) {
      try {
        await this.placeField.fill(String(declarationData.place));
        await this.page.keyboard.press('Tab');
      } catch (e) {
        console.log('⚠️ Place fill failed:', e.message);
      }
    }
  }

  // ==================== SCREENSHOT CAPTURE ====================
  async captureDialogScreenshot(testCaseNo, message) {
    try {
      // Inject a temporary banner at the top of the page that shows
      // the dialog message, so the screenshot clearly captures what
      // the JS dialog said even though native browser dialogs cannot
      // themselves be screenshotted.
      await this.page.evaluate((msg) => {
        try {
          const existing = document.getElementById('automation-dialog-banner');
          if (existing) existing.remove();

          const banner = document.createElement('div');
          banner.id = 'automation-dialog-banner';
          banner.innerText = msg || 'Dialog';
          banner.style.position = 'fixed';
          banner.style.top = '12%';
          banner.style.left = '50%';
          banner.style.transform = 'translateX(-50%)';
          banner.style.zIndex = '2147483647';
          banner.style.background = 'rgba(0, 0, 0, 0.85)';
          banner.style.color = '#fff';
          banner.style.padding = '12px 20px';
          banner.style.borderRadius = '6px';
          banner.style.fontFamily = 'Arial, sans-serif';
          banner.style.fontSize = '14px';
          banner.style.maxWidth = '80%';
          banner.style.textAlign = 'center';
          banner.style.boxShadow = '0 4px 12px rgba(0,0,0,0.3)';
          document.body.appendChild(banner);
        } catch (_) {
          // non-blocking if banner injection fails
        }
      }, message || '');

      await this.page.waitForTimeout(150);
      const path = await this.captureScreenshot(testCaseNo, 'dialog');

      // Clean up the injected banner so it does not affect
      // subsequent steps or screenshots.
      await this.page.evaluate(() => {
        const existing = document.getElementById('automation-dialog-banner');
        if (existing) existing.remove();
      }).catch(() => {});

      return path;
    } catch (error) {
      console.log(`⚠️ Failed to capture dialog screenshot: ${error.message}`);
      return null;
    }
  }

  async captureScreenshot(testCaseNo, errorType = 'error') {
    try {
      const timestamp = new Date().toISOString().replace(/[:.]/g, '-').split('-').slice(0, -1).join('-');
      const filename = `error-${testCaseNo}-${errorType}-${timestamp}.png`;
      const filepath = `./test-results/Fullform/error-screenshots/${filename}`;
      
      // Create directory if it doesn't exist
      const fs = require('fs');
      const dir = './test-results/Fullform/error-screenshots';
      if (!fs.existsSync(dir)) {
        fs.mkdirSync(dir, { recursive: true });
      }

      // Inject a small label with the test case number into the page so
      // that each screenshot visibly shows which TC it belongs to.
      const labelText = `TC: ${testCaseNo || 'N/A'} | ${errorType}`;
      try {
        await this.page.evaluate((text) => {
          try {
            const existing = document.getElementById('automation-screenshot-label');
            if (existing) existing.remove();

            const label = document.createElement('div');
            label.id = 'automation-screenshot-label';
            label.textContent = text;
            label.style.position = 'fixed';
            label.style.bottom = '8px';
            label.style.right = '8px';
            label.style.zIndex = '2147483647';
            label.style.background = 'rgba(0,0,0,0.75)';
            label.style.color = '#fff';
            label.style.padding = '4px 10px';
            label.style.borderRadius = '4px';
            label.style.fontFamily = 'Arial, sans-serif';
            label.style.fontSize = '11px';
            label.style.maxWidth = '60%';
            label.style.whiteSpace = 'nowrap';
            label.style.overflow = 'hidden';
            label.style.textOverflow = 'ellipsis';
            document.body.appendChild(label);
          } catch (_) {
            // non-blocking if label injection fails
          }
        }, labelText);
        await this.page.waitForTimeout(80);
      } catch (_) {
        // ignore overlay failures
      }

      // Shorter timeout and non-blocking failure handling so that
      // repeated screenshot timeouts do not make the suite appear stuck.
      await this.page.screenshot({ path: filepath, timeout: 4000, fullPage: false }).catch(err => {
        console.log(`⚠️ Non-blocking screenshot failure (captureScreenshot): ${err.message}`);
      });

      // Clean up the overlay label so it does not affect
      // subsequent interactions or screenshots.
      await this.page.evaluate(() => {
        const existing = document.getElementById('automation-screenshot-label');
        if (existing) existing.remove();
      }).catch(() => {});
      console.log(`📸 Screenshot saved: ${filepath}`);
      return filepath;
    } catch (error) {
      console.log(`⚠️ Failed to capture screenshot: ${error.message}`);
      return null;
    }
  }
}

module.exports = PANApplicationForm;
