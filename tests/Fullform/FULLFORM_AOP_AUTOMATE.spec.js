const { test, expect } = require("@playwright/test");
const { config } = require("../../config/config.js");
const xlsx = require('xlsx');

const workbook = xlsx.readFile('./testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx');
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const data = xlsx.utils.sheet_to_json(sheet);

// New test file: waits for dropdown to load after valid PAN entry and Tab

test('Fullform Flow - Automated PAN Dropdown Wait', async ({ page }) => {
  const startUrl = config.baseURL;

  // Global dialog handler to capture any validation popups
  let dialogError = null;
  const dialogHandler = async (dialog) => {
    dialogError = dialog.message();
    console.log(`🎯 Dialog captured for current test case: "${dialogError}"`);
    await dialog.accept();
  };
  page.on('dialog', dialogHandler);

  for (const row of data) {
    // Reset dialog error for each test case (row)
    dialogError = null;
    const panTypeValue = row['PanType'];
    const category = row['Category'];
    const lastName = row['Last_name'];
    const Mobile_no = String(row['Mobile_Number']);
    const Email_ID = row['Email_ID'];
    const Reg = row['Reg_no'];
    const C_addr1 = row['C_addr1'];
    const C_addr2 = row['C_addr2'];
    const C_addr3 = row['C_addr2'];
    const C_addr4 = row['C_addr4'];
    const C_town = row['C_town'];
    const C_Pincode = row['C_PinCode'];
    const Landline = row['Landline_Number'];
    const O_addr1 = row['O_addr1'];
    const O_addr2 = row['O_addr2'];
    const O_addr3 = row['O_addr3'];
    const O_addr4 = row['O_addr4'];
    const O_town = row['O_town'];
    const O_PinCode = row['O_PinCode'];
    const Country_Code = row['Country_Code'];
    const RA_PAN = row['RA_PAN'];
    const RA_Aadhaar = row['RA_Aadhaar'];
    const RA_FN = row['RA_First_Name'];
    const RA_MN = row['RA_Middle_Name'];
    const RA_LN = row['RA_Last_Name'];
    const RA_addr1 = row['Flat / Room / Door / Block No. (RA)'];
    const RA_addr2 = row['Name of Premises/Building/Village (RA)'];
    const RA_addr3 = row['Road/Street/Lane/Post Office (RA)'];
    const RA_addr4 = row['Area/Locality/Taluka/Sub-Division (RA)'];
    const RA_town = row['Town/City/District (RA)'];
    const RA_state = row['State/Union Territory (RA)'];
    const RA_pincode = row['Pin Code (RA)'];
    const RA_areacode = row['Area / STD Code(RA)'];
    const RA_Landline = row['Landline Number (RA)'];
    const RA_Mobile_no = row['Mobile Number (RA)'];
    const RA_email_id = row['Email ID (RA)'];
    const AreaCode = row['Area code'];
    const AOType = row['AO type'];
    const Range_Code = row['Range code'];
    const AO_no = row['AO No.'];
    const Name = row['Name'];
    const Designation = row['Designation'];
    const Place = row['Place'];

    await page.goto(startUrl);
    const AllowAll = page.locator('button:has-text("Allow all")');
    if (await AllowAll.isVisible()) {
      await AllowAll.click();
    }
    await page.selectOption('select[name="requestType"]', panTypeValue);
    await page.selectOption('select[name="category"]', category);
    await page.fill('#l_name_end', lastName);
    await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
    await page.fill('#email_id2', Email_ID);
    await page.fill('#rvContactNo', Mobile_no);
    await page.check('#consent');
    await page.locator('#submitForm').click();

    // If any error dialog appeared for this test case, stop here and move to next row
    if (dialogError) {
      console.log(`⛔ Stopping current test case due to error: ${dialogError}`);
      // Small wait before continuing to next case
      await page.waitForTimeout(500);
      continue;
    }
    await page.locator('#NewToken').click();
    //await page.locator('input[type="radio"][value="0054261200"]').check();
    //await page.locator('#submitForm11').click();
    await page.locator('#submitForm').click(); 
    await page.check('#eVerfication1');
    await page.check('#appli_epan_op1_y');
    if (Reg) {
      await page.evaluate((value) => {
        const el = document.querySelector('#reg_num');
        if (el) {
          try { el.removeAttribute('readonly'); } catch (_) {}
          el.value = value;
        }
      }, String(Reg));
    }
    await page.locator('span', { hasText: 'Contact & other details' }).click();
    await page.check('#no_income');
    await page.check('#add_comm_ca');
    await page.fill('#cFlat', C_addr1);
    await page.fill('#cName', C_addr2);
    await page.fill('#cRoad', C_addr3);
    await page.fill('#cArea', C_addr4);
    await page.fill('#cCountry', C_town);
    await page.locator('#country_name_comm').selectOption("INDIA");
    await page.waitForTimeout(3000);
    await page.locator('#state_communication').selectOption("MAHARASHTRA");
    await page.waitForTimeout(3000);
    await page.fill('#comm_pin_code', String(C_Pincode));
    await page.fill('#oFlat', O_addr1);
    await page.fill('#oName', O_addr2);
    await page.fill('#oRoad', O_addr3);
    await page.fill('#oArea', O_addr4);
    await page.fill('#oCountry', O_town);
    await page.locator('#country_name_ofc').selectOption("INDIA");
    await page.waitForTimeout(1000);
    await page.locator('#state_office').selectOption("MAHARASHTRA");
    await page.waitForTimeout(1000);
    await page.fill('#ofc_pin_code', String(O_PinCode));
    await page.selectOption('#tel_num_isdcode', Country_Code);
    await page.waitForTimeout(4000);
    await page.fill('#tel_num', String(Landline));
    expect(await page.locator('#rep_ase_yes').isChecked()).toBeTruthy();
    expect(await page.locator('#ra_pan_Id').isChecked()).toBeTruthy();
  // --- RA PAN entry and dropdown wait logic ---
  await page.fill('#representativePan_Id', RA_PAN);
  await page.keyboard.press('Tab');
  //await page.fill('#representativeFirstName_Id', String(RA_FN));
  //await page.fill('#representativeMiddleName_Id', String(RA_MN));
  await page.fill('#representativeLastName_Id', String(RA_LN));
  await page.fill('#ra_address_Flat_Id', RA_addr1);
  await page.fill('#ra_address_Name_Id', RA_addr2);
  await page.fill('#ra_address_Road_Id', RA_addr3);
  await page.fill('#ra_address_Area_Id', RA_addr4);
  await page.fill('#ra_address_Town_Id', RA_town);
  await page.selectOption('#rvRAcountryId', { label: 'INDIA (91)' });
  await page.waitForTimeout(2000);
  await page.locator('#ra_address_StateCode_Id').selectOption("MAHARASHTRA");
  await page.waitForTimeout(1000);
  await page.fill('#ra_address_Pincode_Id', String(RA_pincode));
  await page.locator('#select2-ra_isd_code_Id-container').click();
  await page.locator('.select2-results__option', { hasText: 'INDIA (91)' }).click();
  await page.waitForTimeout(2000);
  await page.fill('#ra_std_code_Id', String(RA_areacode));
  await page.fill('#ra_mobileNo_Id', String(RA_Mobile_no));
  await page.fill("#ra_landline_Id", String(RA_Landline));
  await page.fill('#ra_email_Id', RA_email_id);
  // Open the POI dropdown and select 'Passport'
  await page.locator('#select2-ra_poiCode-container').click();
  await page.waitForSelector('.select2-results__option:has-text("Passport")', { timeout: 10000 });
  await page.click('.select2-results__option:has-text("Passport")');
  await page.selectOption('#ra_poaCode', { label: 'Passport' });
  await page.locator('span', { hasText: 'AO Code' }).click();
    await page.fill('#area_code', AreaCode);
    await page.fill('#ao_type', AOType);
    await page.fill('#range_code', Range_Code);
    await page.fill('#ao_num', AO_no);
    await page.locator('span', { hasText: 'Document details' }).click();
    await page.locator('#poidCode').selectOption("Certificate of Registration Number issued by any other Competent Authority");
    await page.locator('#poaCode').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
    await page.locator('#proof_dob_code').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
    await page.locator('#verifierName').fill("VAZE");
    await page.evaluate(() => {
      const sel = document.querySelector('#capacityVerifier');
      if (sel) {
        const opt = Array.from(sel.options).find(o => o.text.trim() === 'Authorized Signatory');
        if (opt) { sel.value = opt.value; sel.dispatchEvent(new Event('change', { bubbles: true })); }
      }
    });
    await page.locator('#verifierPlace').fill("MUMBAI");
    await page.fill('#declarationName', String(Name));
    await page.fill('#designation', Designation);
    //await page.fill('#declarationPlace', String(Place));
    //await page.locator('#declarationCheck').check();
    await page.locator('#submitFormSTM').click();
    await page.locator('#confirmSubmit').click();
    await page.waitForTimeout(2000);
    // Select Demand Draft payment mode (radio button)
    await page.locator('input[type="radio"][value="01"]').check();
    //await page.check('#dd');
    await page.locator('#ddNo').fill("23423234234234");
    await page.fill('#ddDate', '12022005');

   await page.waitForFunction(() => {
   const input = document.querySelector('#ddDate');
   return input && input.value.includes('/');
 });

 await page.inputValue('#ddDate');
    await page.locator('#ddBank').fill("HDFC");
    //await page.locator('#ddBranchName').fill("MUMBAI");
    await page.check('#agree');
    await page.locator('#pay').click();
    await page.locator('#submitPdf').click();

    // Final safety check: if an error dialog appeared late in the flow,
    // stop this test case and move to the next row.
    if (dialogError) {
      console.log(`⛔ Stopping current test case at final step due to error: ${dialogError}`);
      await page.waitForTimeout(500);
      continue;
    }
    

    await page.waitForTimeout(3000);
    // Click the Download PDF button
    await page.click('button[type="button"][value="Download PDF"]');
    return;
  }

  page.off('dialog', dialogHandler);
});
