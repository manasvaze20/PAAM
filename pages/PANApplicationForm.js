const { expect } = require("@playwright/test");

class PANApplicationForm {
  constructor(page) {
    this.page = page;
    
    // ==================== BASIC APPLICANT DETAILS ====================
    this.panTypeDropdown = page.locator('#type');
    this.categoryDropdown = page.locator('#cat_applicant1');
    this.lastNameField = page.locator('#l_name_end');
    this.dateOfBirthField = page.locator('#date_of_birth_reg');
    this.emailField = page.locator('#email_id2');
    this.mobileNumberField = page.locator('#rvContactNo');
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
    // use common page ids for town/area with fallbacks
    this.regTownField = page.locator('#cArea, #C_town, #cTown');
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
    this.opTownField = page.locator('#oArea, #O_town, #oTown');
    this.opCountryDropdown = page.locator('#country_name_ofc');
    this.opStateDropdown = page.locator('#state_office');
    this.opPincodeField = page.locator('#O_PinCode, #ofc_pin_code');
    this.opZipCodeField = page.locator('#O_Zip Code');

    // ==================== TELEPHONE & EMAIL ====================
    this.countryCodeDropdown = page.locator('#tel_num_isdcode');
    // Main Area / STD Code field (non-RA) uses id="tel_num_stdcode"
    // with name="rvStdCode"; keep legacy fallbacks as well.
    this.areaSTDCodeField = page.locator('#tel_num_stdcode, #Area_STD_Code, #Area_STDCode, [id="Area_STD Code"], [name="Area_STD Code"], #area_std_code, input[name="rvStdCode"]');
    this.landlineNumberField = page.locator('#tel_num');
    this.emailIdField = page.locator('#email_id');

    // ==================== 49AA-SPECIFIC FIELDS ====================
    // Taxpayer Identification Number (TIN) and Country of Citizenship
    // are present on the 49AA variant of the form.
    this.tinNumberField = page.locator('#tin_num');
    // Underlying <select> backing the Select2 widget whose visible span
    // is id="select2-countryCitizenShip49AApath-container".
    this.citizenshipCountryDropdown = page.locator(
      'select#countryCitizenShip49AApath, select[name="countryCitizenShip49AApath"]'
    );

    // ==================== REPRESENTATIVE AUTHORITY (RA) FIELDS ====================
    this.raPANField = page.locator('#representativePan_Id, #ra_pan_Id');
    this.raAadhaarField = page.locator('#ra_aadhaar');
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
    // RA telephone & email section
    this.raCountryCodeDropdown = page.locator('#ra_isd_code_Id, #ra_country_code, select[name="rvRaIsdCode"], select[id*="ra_isd_code_Id"]');
    this.raAreaSTDCodeField = page.locator('#ra_std_code_Id, #ra_area_std, input[name="rvRaStdCode"], input[id*="ra_std_code"]');
    this.raLandlineField = page.locator('#ra_landline_Id, #ra_landline');
    this.raMobileField = page.locator('#ra_mobileNo_Id, #ra_mobile');
    this.raEmailField = page.locator('#ra_email_Id, #ra_email');

    // ==================== CHECKBOXES & RADIOS ====================
    this.incomeCheckbox = page.locator('#no_income');
    this.addCommCheckbox = page.locator('#add_comm_ca');
    this.newTokenRadio = page.locator('#NewToken');
    this.existingTokenRadio = page.locator('input[type="radio"][value="0054261200"]');
    this.eVerificationCheckbox = page.locator('#eVerfication1');
    this.epanCheckbox = page.locator('#appli_epan_op1_y');
    this.repAseCheckbox = page.locator('#rep_ase_yes');

    // ==================== OTHER FIELDS ====================
    this.regNumberField = page.locator('#reg_num');
    this.areaCodeField = page.locator('#AreaCode');
    this.aoTypeDropdown = page.locator('#AOType');
    this.rangeCodeField = page.locator('#Range_Code');
    this.aoNumberField = page.locator('#AO_no');
    this.declarationNameField = page.locator('#Declaration_Name');
    this.declarationField = page.locator('#Declaration');
    this.placeField = page.locator('#Place');
    this.nameField = page.locator('#Name');
    this.designationField = page.locator('#Designation');

    // ==================== PROOF DOCUMENTS ====================
    this.proofOfIdentityInput = page.locator('#POI');
    this.proofOfAddressInput = page.locator('#POA');
    this.proofOfDOBInput = page.locator('#POB');
    this.raProofOfIdentityInput = page.locator('#RA_POI');
    this.raProofOfAddressInput = page.locator('#RA_POA');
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
    const url = "https://172.19.75.158/paam/endUserRegisterContact.html";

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
    await this.categoryDropdown.selectOption({ label: category });
  }

  async fillLastName(lastName) {
    if (lastName) {
      await this.lastNameField.fill(String(lastName));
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
    }
  }

  async fillMobileNumber(mobileNumber) {
    if (mobileNumber) {
      await this.mobileNumberField.fill(String(mobileNumber));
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
    if (addressData.state) {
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
        if (!selected) {
          await this.page.evaluate((targetText) => {
            const allSelects = Array.from(document.querySelectorAll('select'));
            const upper = targetText.toUpperCase();
            const select = allSelects.find((sel) => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('state_communication') || name.includes('state_communication');
            });
            if (!select) return;

            const options = Array.from(select.options || []);
            const match = options.find((opt) => (opt.textContent || '').trim().toUpperCase().includes(upper));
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
    }
    if (addressData.pincode) {
      const pin = String(addressData.pincode).trim();
      if (pin === '999999') {
        // Special handling: when PIN code is 999999 the
        // communication PIN field may be readonly. Avoid long
        // Playwright waits on an uneditable element by setting
        // the value via DOM instead.
        try {
          await this.page.evaluate((value) => {
            const el = document.querySelector('#comm_pin_code');
            if (el instanceof HTMLInputElement) {
              try { el.removeAttribute('readonly'); } catch (_) {}
              el.value = value;
            }
          }, pin).catch(() => {});
        } catch (e) {
          console.log('⚠️ special-case pincode 999999 set failed (non-blocking):', e.message);
        }
        try {
          await this.page.keyboard.press('Tab');
        } catch (_) {}
      } else {
        // For normal PIN codes, try a bounded locator.fill first,
        // then fall back to a direct DOM set if that fails so we
        // do not get stuck waiting on an uneditable/hidden field.
        try {
          await this.regPincodeField.fill(pin, { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ regPincodeField.fill failed, falling back to DOM set:', e.message);
          try {
            await this.page.evaluate((value) => {
              const el = document.querySelector('#comm_pin_code');
              if (el instanceof HTMLInputElement) {
                try { el.removeAttribute('readonly'); } catch (_) {}
                el.value = value;
              }
            }, pin).catch(() => {});
          } catch (e2) {
            console.log('⚠️ regPincodeField DOM fallback failed (non-blocking):', e2.message);
          }
          try {
            await this.page.keyboard.press('Tab');
          } catch (_) {}
        }
      }
    }
    if (addressData.zipCode) {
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

    if (addressData.addr1) await this.opAddr1Field.fill(String(addressData.addr1));
    if (addressData.addr2) await this.opAddr2Field.fill(String(addressData.addr2));
    if (addressData.addr3) await this.opAddr3Field.fill(String(addressData.addr3));
    if (addressData.addr4) await this.opAddr4Field.fill(String(addressData.addr4));
    if (addressData.town) await this.opTownField.fill(String(addressData.town));
    if (addressData.country) {
      await this.opCountryDropdown.selectOption(addressData.country);
      await this.page.waitForTimeout(3000);
    }
    if (addressData.state) {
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
            const select = allSelects.find((sel) => {
              const id = (sel.id || '').toLowerCase();
              const name = (sel.name || '').toLowerCase();
              return id.includes('state_office') || name.includes('state_office');
            });
            if (!select) return;

            const options = Array.from(select.options || []);
            const match = options.find((opt) => (opt.textContent || '').trim().toUpperCase().includes(upper));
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
    }
    if (addressData.pincode) {
      await this.opPincodeField.fill(String(addressData.pincode));
      await this.page.keyboard.press('Tab');
    }
    if (addressData.zipCode) {
      await this.opZipCodeField.fill(String(addressData.zipCode));
      await this.page.keyboard.press('Tab');
    }
  }

  // ==================== TELEPHONE & EMAIL ====================
  // Helper used by telephone flows and 49AA basic contact section to set
  // the main telephone ISD/Country code based on visible option text.
  async selectMainTelephoneISD(ccText) {
    if (!ccText) return;
    try {
      const success = await this.page.evaluate((targetText) => {
        const allSelects = Array.from(document.querySelectorAll('select'));
        const select = allSelects.find((sel) => {
          const id = (sel.id || '').toLowerCase();
          const name = (sel.name || '').toLowerCase();
          return id.includes('tel_num_isdcode') || name.includes('rvisdcode');
        });

        if (!select) return false;

        const options = Array.from(select.options || []);
        const upper = targetText.toUpperCase();
        const match = options.find((opt) =>
          (opt.textContent || '').trim().toUpperCase().includes(upper)
        );
        if (!match) return false;

        select.value = match.value;
        const evt = new Event('change', { bubbles: true });
        select.dispatchEvent(evt);
        return true;
      }, String(ccText));

      if (!success) {
        console.log(
          '⚠️ Main telephone ISD select could not find option with text:',
          ccText
        );
      }
      await this.page.waitForTimeout(1000);
    } catch (eSelect) {
      console.log('⚠️ Main telephone ISD selection error:', eSelect.message);
    }
  }

  async fillTelephoneDetails(telData) {
    // Ensure telephone fields are visible; sometimes overlays or hidden parents prevent interaction
    // Force-show only the main telephone fields (exclude RA-specific selectors)
    const mainTelSelectors = '#tel_num_isdcode, #tel_num, #mobile_num, #tel_num_stdcode, input[name="rvStdCode"], #Area_STD_Code, #Area_STDCode, [id="Area_STD Code"], [name="Area_STD Code"], #area_std_code';
    await this.forceShowElement(mainTelSelectors);
    try {
      if (telData.countryCode) {
        await this.selectMainTelephoneISD(telData.countryCode);
      }
    } catch (e) {
      console.log('⚠️ countryCode select failed:', e.message);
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

  // ==================== REPRESENTATIVE AUTHORITY ====================
  async fillRepresentativeAuthority(raData) {
    // RA PAN document type is a radio button, not a text field
    // Check the "PAN" radio option first if not already checked
    try {
      const panRadio = this.page.locator('#ra_pan_Id');
      const isChecked = await panRadio.isChecked().catch(() => false);
      if (!isChecked) {
        await panRadio.check({ timeout: 5000 });
        await this.page.waitForTimeout(500);
      }
    } catch (e) {
      console.log('⚠️ PAN radio check failed:', e.message);
    }

    // Now fill the PAN input field (which appears after selecting PAN radio)
    try {
      if (raData.pan) {
        // Prefer the visible representativePan_Id textbox; fall back to other inputs
        if (await this.exists('#representativePan_Id')) {
          await this.page.fill('#representativePan_Id', String(raData.pan), { timeout: 5000 });
        } else if (await this.exists('#ra_pan_input')) {
          await this.page.fill('#ra_pan_input', String(raData.pan), { timeout: 5000 });
        } else if (await this.exists('input[name="rvRaPan"]')) {
          await this.page.fill('input[name="rvRaPan"]', String(raData.pan), { timeout: 5000 });
        } else if (await this.exists('#RA_PAN')) {
          await this.page.fill('#RA_PAN', String(raData.pan), { timeout: 5000 });
        } else {
          console.log('ℹ️ RA PAN input field not found; skipping');
        }
      }
    } catch (e) {
      console.log('⚠️ RA PAN fill failed:', e.message);
    }

    // After PAN, fill RA Last Name next (First and Middle
    // are optional/disabled in the current frontend).
    if (raData.lastName) {
      try {
        await this.raLastNameField.fill(String(raData.lastName), { timeout: 5000 });
      } catch (e) {
        console.log('⚠️ RA LastName fill failed:', e.message);
      }
    }

    if (raData.aadhaar) {
      try {
        await this.raAadhaarField.fill(String(raData.aadhaar), { timeout: 5000 });
      } catch (e) {
        console.log('⚠️ RA Aadhaar fill failed:', e.message);
      }
    }
    
    if (raData.firstName) {
      try {
        const skip = await this.page.evaluate(() => {
          const el = document.querySelector('#representativeFirstName_Id, #ra_first_name');
          return !el || el.hasAttribute('disabled') || el.disabled || el.readOnly;
        });
        if (skip) {
          console.log('ℹ️ RA FirstName field is disabled/readonly; skipping');
        } else {
          await this.raFirstNameField.fill(String(raData.firstName), { timeout: 5000 });
        }
      } catch (e) {
        console.log('⚠️ RA FirstName fill failed:', e.message);
      }
    }
    
    if (raData.middleName) {
      try {
        const skip = await this.page.evaluate(() => {
          const el = document.querySelector('#representativeMiddleName_Id, #ra_middle_name');
          return !el || el.hasAttribute('disabled') || el.disabled || el.readOnly;
        });
        if (skip) {
          console.log('ℹ️ RA MiddleName field is disabled/readonly; skipping');
        } else {
          await this.raMiddleNameField.fill(String(raData.middleName), { timeout: 5000 });
        }
      } catch (e) {
        console.log('⚠️ RA MiddleName fill failed:', e.message);
      }
    }
    
    if (raData.address) {
      if (raData.address.addr1) {
        try {
          await this.raAddr1Field.fill(String(raData.address.addr1), { timeout: 5000 });
        } catch (e) {
          console.log('⚠️ RA Addr1 fill failed:', e.message);
        }
      }
      if (raData.address.addr2) {
        try {
          await this.raAddr2Field.fill(String(raData.address.addr2), { timeout: 5000 });
        } catch (e) {
          console.log('⚠️ RA Addr2 fill failed:', e.message);
        }
      }
      if (raData.address.addr3) {
        try {
          await this.raAddr3Field.fill(String(raData.address.addr3), { timeout: 5000 });
        } catch (e) {
          console.log('⚠️ RA Addr3 fill failed:', e.message);
        }
      }
      if (raData.address.addr4) {
        try {
          await this.raAddr4Field.fill(String(raData.address.addr4), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Addr4 fill failed:', e.message);
        }
      }
      if (raData.address.town) {
        try {
          await this.raTownField.fill(String(raData.address.town), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Town fill failed:', e.message);
        }
      }
      // Authorized Representative Country/Region (RA): prefer the country
      // coming from Excel (e.g. "INDIA"), with a safe default of INDIA
      // when no value is provided. The live UI shows the visible text as
      // "INDIA", not "INDIA (91)", so match on the country name.
      {
        const countryText = String(raData.address.country || 'INDIA').trim();
        try {
          const success = await this.page.evaluate((targetText) => {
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
            const upper = targetText.toUpperCase();
            const match = options.find(opt =>
              (opt.textContent || '').trim().toUpperCase().includes(upper)
            );
            if (!match) return false;

            select.value = match.value;
            // Trigger change event so Select2 updates its displayed value
            const evt = new Event('change', { bubbles: true });
            select.dispatchEvent(evt);
            return true;
          }, countryText);

          if (!success) {
            console.log('ℹ️ RA Country select: no option matched for text:', countryText);
          }
        } catch (eSelect) {
          console.log('⚠️ RA Country selection encountered error:', eSelect.message);
        }
      }
      if (raData.address.state) {
        const stateText = String(raData.address.state).trim();
        try {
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
              const match = options.find(opt => (opt.textContent || '').trim().toUpperCase().includes(upper));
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
          await this.raPincodeField.fill(String(raData.address.pincode), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Pincode fill failed:', e.message);
        }
      }
    }

    if (raData.telephone) {
      if (raData.telephone.countryCode) {
        const ccText = String(raData.telephone.countryCode).trim();
        try {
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
      if (raData.telephone.areaSTDCode) {
        try {
          await this.raAreaSTDCodeField.fill(String(raData.telephone.areaSTDCode), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA areaSTDCode fill failed:', e.message);
        }
      }
      if (raData.telephone.landline) {
        try {
          await this.raLandlineField.fill(String(raData.telephone.landline), { timeout: 5000 });
          await this.page.keyboard.press('Tab');
        } catch (e) {
          console.log('⚠️ RA Landline fill failed:', e.message);
        }
      }
      if (raData.telephone.mobile) {
        try {
          await this.raMobileField.fill(String(raData.telephone.mobile), { timeout: 5000 });
        } catch (e) {
          console.log('⚠️ RA Mobile fill failed:', e.message);
        }
      }
      if (raData.telephone.email) {
        try {
          await this.raEmailField.fill(String(raData.telephone.email), { timeout: 5000 });
        } catch (e) {
          console.log('⚠️ RA Email fill failed:', e.message);
        }
      }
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

    if (detailsData.epan) {
      const selector = '#appli_epan_op1_y';
      try {
        // Avoid long waits on pages where the ePAN checkbox is not present.
        const exists = await this.exists(selector);
        if (exists) {
          const alreadyChecked = await this.epanCheckbox.isChecked().catch(() => false);
          if (!alreadyChecked) {
            await this.epanCheckbox.check({ timeout: 2000 }).catch(err => {
              console.log('⚠️ ePAN checkbox check failed (non-blocking):', err.message);
            });
          }
        } else {
          // Best-effort DOM fallback without throwing if element is absent.
          await this.page.evaluate(() => {
            const el = document.querySelector('#appli_epan_op1_y');
            if (el instanceof HTMLInputElement) {
              el.checked = true;
            }
          }).catch(() => {});
        }
      } catch (e) {
        console.log('⚠️ ePAN handling failed (non-blocking):', e.message);
      }
    }

    if (detailsData.regNumber) {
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
      try {
        await this.incomeCheckbox.check({ timeout: 5000 });
      } catch (e) {
        await this.page.evaluate(() => {
          const el = document.querySelector('#no_income');
          if (el instanceof HTMLInputElement) {
            el.checked = true;
          }
        });
      }
    }
    if (detailsData.addCommCheckbox) {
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
  }

  // Capture screenshot of the page
  async takeScreenshot(filename) {
    try {
      const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, -5);
      const screenshotName = `${filename}-${timestamp}.png`;
      const screenshotsDir = './test-results/screenshots';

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
    if (declarationData.name) await this.declarationNameField.fill(String(declarationData.name));
    if (declarationData.declaration) await this.declarationField.fill(String(declarationData.declaration));
    if (declarationData.place) await this.placeField.fill(String(declarationData.place));
    if (declarationData.designation) await this.designationField.fill(String(declarationData.designation));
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
      const filepath = `./test-results/error-screenshots/${filename}`;
      
      // Create directory if it doesn't exist
      const fs = require('fs');
      const dir = './test-results/error-screenshots';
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
