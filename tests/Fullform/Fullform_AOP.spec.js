const { test, expect } = require("@playwright/test");
const { config } = require("../../config/config.js");
const xlsx = require('xlsx');
const path = require('path');

const workbook = xlsx.readFile('./testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx');
const sheetName = workbook.SheetNames[0];
const sheet = workbook.Sheets[sheetName];
const data = xlsx.utils.sheet_to_json(sheet);
const row = data[0];

test('Fullform Flow', async ({ page }) => {

  for (const row of data) {
    const srno = row['Test_case_no'];
    const panTypeValue = row['PanType'];
    const category = row['Category'];
    const Title = row['Title'];
    const lastName = row['Last_name'];
    const Mobile_no = String(row['Mobile_Number']);
    const Email_ID = row['Email_ID'];
    //const dob = row['DateOfBirth'];

    const Reg = row['Reg_no'];
    const Income_checkbox = row['Income_checkbox'];
    const add_com = row['Add_of_com'];
    const C_addr1 = row['C_addr1'];
    const C_addr2 = row['C_addr2'];
    const C_addr3 = row['C_addr2'];
    const C_addr4 = row['C_addr4'];
    const C_town = row['C_town'];
    const C_Country = row['C_Country_Name'];
    const C_state = row['C_state'];
    const C_Pincode = row['C_PinCode'];
    const C_zip_code = row['C_Zip Code'];
    const Landline = row['Landline_Number'];
    const O_addr1 = row['O_addr1'];
    const O_addr2 = row['O_addr2'];
    const O_addr3 = row['O_addr3'];
    const O_addr4 = row['O_addr4'];
    const O_town = row['O_town'];
    const O_Country = row['O_Country_Name'];
    const O_state = row['O_state'];
    const O_PinCode = row['O_PinCode'];
    const O_Zip_Code = row['O_Zip Code'];
    const Country_Code = row['Country_Code'];
    const Area_STD = row['Area_STD Code'];
    const email = row['Email_ID'];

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
    const RA_country = row['Country Name (RA)'];
    const RA_state = row['State/Union Territory (RA)'];
    const RA_pincode = row['Pin Code (RA)'];
    const RA_zip_code = row['Zip Code (RA)'];
    const RA_ISD_code = row['Country code (ISD code) (RA)'];
    const RA_areacode = row['Area / STD Code(RA)'];
    const RA_Landline = row['Landline Number (RA)'];
    const RA_Mobile_no = row['Mobile Number (RA)'];
    const RA_email_id = row['Email ID (RA)'];
    const RA_POI = row['Proof of identity'];
    const RA_POA = row['Proof of address'];
    const AreaCode = row['Area code'];
    const AOType = row['AO type'];
    const Range_Code = row['Range code'];
    const AO_no = row['AO No.'];
    const POI = row['Proof of identity'];
    const POA = row['Proof of address'];
    const POB = row['Proof of date of birth'];
    const Declaration_Name = row['Declaration Name'];
    const Declaration = row['Declaration'];
    const Place = row['Place'];
    const Name = row['Name'];
    const Designation = row['Designation'];


    await page.goto(config.baseURL);
    console.log(await page.title());
    //await page.getByText('Allow all').click();
    const AllowAll = page.locator('button:has-text("Allow all")');
    if (await AllowAll.isVisible()) {
      await AllowAll.click();
    }

    await page.selectOption('select[name="requestType"]', panTypeValue);
    //await page.selectOption('select[name="rvNameInitials"]', Title);
    await page.selectOption('select[name="category"]', category);
    await page.fill('#l_name_end', lastName);
    await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
    //await page.locator('#date_of_birth_reg').fill(data.DateOfBirth || "08/02/1993").then(() => page.keyboard.press('Tab'));
    //page.keyboard.press('Tab')
    await page.fill('#email_id2', Email_ID);
    await page.fill('#rvContactNo', Mobile_no);
    await page.check('#consent');
    await page.locator('#submitForm').click();
    const dialogPromise = page.waitForEvent('dialog', { timeout: 5000 }).catch(() => null);

    //New Token
    // await page.locator('#NewToken').click(); 
    //await page.locator('#submitForm').click();

    //Existing token
    await page.locator('input[type="radio"][value="0054261200"]').check();
    await page.locator('#submitForm11').click();

    //Applicant detail

    await page.check('#eVerfication1');
    await page.check('#appli_epan_op1_y');
    await page.fill('#reg_num', String(Reg));
    //await page.locator('#fullForm').click();
    await page.locator('span', { hasText: 'Contact & other details' }).click();

    //contact & other details Page

    await page.check('#no_income');
    await page.check('#add_comm_ca');

    //communication address
    await page.fill('#cFlat', C_addr1);
    await page.fill('#cName', C_addr2);
    await page.fill('#cRoad', C_addr3);
    await page.fill('#cArea', C_addr4);
    await page.fill('#cArea', C_town);
    await page.locator('#country_name_comm').selectOption("INDIA");
    await page.waitForTimeout(3000);
    await page.locator('#state_communication').selectOption("MAHARASHTRA");
    await page.waitForTimeout(3000);
    //await page.selectOption('#country_name_ofc', C_Country);
    //await page.selectOption('#state_office', C_state);
    await page.fill('#comm_pin_code', String(C_Pincode));
    //await page.fill('#comm_zip_code', String(C_zip_code));

    //office address
    await page.fill('#oFlat', O_addr1);
    await page.fill('#oName', O_addr2);
    await page.fill('#oRoad', O_addr3);
    await page.fill('#oArea', O_addr4);
    await page.fill('#oArea', O_town);
    await page.locator('#country_name_ofc').selectOption("INDIA");
    await page.waitForTimeout(3000);
    await page.locator('#state_office').selectOption("MAHARASHTRA");
    await page.waitForTimeout(3000);
    await page.fill('#ofc_pin_code', String(O_PinCode));
    //await page.fill('#ofc_zip_code', String(O_Zip_Code));


    //Telephone Number & Email ID details

    await page.selectOption('#tel_num_isdcode', Country_Code);
    await page.waitForTimeout(4000);
    await page.fill('#tel_num', String(Landline));
    //await page.fill('#email_id', Email_ID);
    expect(await page.locator('#rep_ase_yes').isChecked()).toBeTruthy();

    //RA fields

    expect(await page.locator('#ra_pan_Id').isChecked()).toBeTruthy();
    //expect(await page.locator('#ra_aadhaar_Id').isChecked()).toBeTruthy();

    await page.fill('#representativePan_Id', RA_PAN).then(() => page.keyboard.press('Tab'));
    page.on('dialog', async dialog => {
      console.log('Category of RA P', dialog.message());
      await dialog.dismiss(); // dismiss instead of accept
    })
    //await page.fill('#representativeAadhaar_Id', RA_Aadhaar);
    await page.fill('#representativeFirstName_Id', String(RA_FN));
    await page.fill('#representativeMiddleName_Id', String(RA_MN));
    await page.fill('#representativeLastName_Id', String(RA_LN));
    await page.fill('#ra_address_Flat_Id', RA_addr1);
    await page.fill('#ra_address_Name_Id', RA_addr2);
    await page.fill('#ra_address_Road_Id', RA_addr3);
    await page.fill('#ra_address_Area_Id', RA_addr4);
    await page.fill('#ra_address_Town_Id', RA_town);
    await page.selectOption('#rvRAcountryId', { label: 'INDIA (91)' });
    await page.waitForTimeout(2000);
    //await page.selectOption('#ra_address_StateCode_Id', RA_state);
    await page.locator('#ra_address_StateCode_Id').selectOption("MAHARASHTRA");
    await page.fill('#ra_address_Pincode_Id', String(RA_pincode));
    await page.fill('#ra_address_zip_Id', String(RA_zip_code));

    await page.locator('#select2-ra_isd_code_Id-container').click();
    await page.locator('.select2-results__option', { hasText: 'INDIA (91)' }).click();

    await page.waitForTimeout(2000);
    await page.fill('#ra_std_code_Id', String(RA_areacode));
    await page.fill('#ra_mobileNo_Id', String(RA_Mobile_no));
    await page.fill("#ra_landline_Id", String(RA_Landline));
    await page.fill('#ra_email_Id', RA_email_id);
    await page.locator('.select2-results__option').filter({ hasText: 'Agreement' }).click();


   //await page.selectOption('#ra_poiCode', { label: 'Agreement' });
    await page.click('.select2-results__option:has-text("Agreement")');

    //await page.locator('#ra_poiCode').selectOption("Agreement");
    await page.selectOption('#ra_poaCode', { label: 'Agreement' });
    await page.locator('span', { hasText: 'AO Code' }).click();

    //Ao code Page

    await page.fill('#area_code', AreaCode);
    await page.fill('#ao_type', AOType);
    await page.fill('#range_code', Range_Code);
    await page.fill('#ao_num', AO_no);
    await page.locator('span', { hasText: 'Document details' }).click();

    //Document details

    await page.locator('#poidCode').selectOption("Certificate of Registration Number issued by any other Competent Authority");
    await page.locator('#poaCode').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
    await page.locator('#proof_dob_code').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
    await page.locator('#verifierName').fill("VAZE");
    await page.locator('#capacityVerifier').selectOption("Authorized Signatory");
    await page.locator('#verifierPlace').fill("MUMBAI");
    await page.fill('#declarationName', String(Name));
    await page.fill('#designation', Designation);
    await page.fill('#declarationPlace', String(Place));
    await page.locator('#declarationCheck').check();
    await page.locator('#submitForm12').click();
    await page.waitForTimeout(3000);
    
    console.log(srno, panTypeValue, category, Title, lastName, Mobile_no, Email_ID);
    return;
  }

});
