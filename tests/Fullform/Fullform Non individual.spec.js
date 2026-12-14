const {test,expect} = require('@playwright/test')
const { config } = require("../../config/config.js");

test('Fullform non-individual', async ({page}) =>
{
        await page.goto(config.baseURL)
        console.log(await page.title());
        await page.getByText('Allow all').click();
        await page.locator('#type').selectOption("New PAN - Indian Citizen (Form 49A)");
        await page.selectOption('#cat_applicant1','ASSOCIATION OF PERSONS');
        //await page.selectOption('#rvNameInitials','');
        await page.locator('#l_name_end').fill("VAZE");
        //await page.locator('#f_name_end').fill("MANAS");
        await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
        await page.locator('#email_id2').fill("manasvaze20@gmail.com");
        await page.locator('#rvContactNo').fill("8097548687");
        await page.check('#consent');
        await page.locator('#submitForm').click();
//Existing token
        //await page.getByText('0054260909').click();
        //await page.locator('#submitForm11').click();
//for new token generation
        await page.locator('#NewToken').click(); 
        await page.locator('#submitForm').click();
        await page.check('#eVerfication1');
        await page.check('#appli_epan_op1_y');
        await page.locator('#reg_num').fill('65755646445');

        await page.locator('#fullForm').click();
        await page.locator('span',{hasText:'Contact & other details'}).click();
        await page.check('#no_income');
        await page.check('#add_comm_ca');

 //communication address

        await page.locator('#cFlat').fill("A/201");
        await page.locator('#cName').fill("SAGAR SAMRAT");
        await page.locator('#cRoad').fill("MAHIM CAUSEWAY");
        await page.locator('#cName').fill("MAHIM WEST");
        await page.locator('#cArea').fill("DADAR");
        await page.locator('#cCountry').fill("PAREL");
        await page.locator('#country_name_comm').selectOption("INDIA");
        await page.waitForTimeout(5000);
        await page.locator('#state_communication').selectOption("MAHARASHTRA");
        await page.waitForTimeout(4000);
        await page.locator('#comm_pin_code').fill("400018");
        await page.locator('#tel_num_isdcode').selectOption("INDIA (91)");

//Office address

        await page.locator('#oFlat').fill("19th floor");
        await page.locator('#oName').fill("Protean eGov");
        await page.locator('#oRoad').fill("Times Tower");
        await page.locator('#oArea').fill("PAREL");
        await page.locator('#oCountry').fill("MUMBAI");
        await page.locator('#country_name_ofc').selectOption("INDIA");
        await page.waitForTimeout(5000);
        await page.locator('#state_office').selectOption("MAHARASHTRA");
        await page.waitForTimeout(4000);
        await page.locator('#ofc_pin_code').fill("400018");
        await page.locator('span',{hasText:'AO Code'}).click();

//ao code page

        //await page.locator('#area_code').fill("MUM").then(() => page.keyboard.press('Tab'));
        const rvAreacode = page.locator('#area_code');
        await rvAreacode.click();
        await rvAreacode.fill("MUM");
        //await page.locator('#area_code').fill("MUM");
        //await page.locator('#ao_type').fill("W").then(() => page.keyboard.press('Tab'));
        await page.locator('#ao_type').fill("W");
        //await page.locator('#range_code').fill("401").then(() => page.keyboard.press('Tab'));
        await page.locator('#range_code').fill("401");
        //await page.locator('#ao_num').fill("92").then(() => page.keyboard.press('Tab'));
        await page.locator('#ao_num').fill("92");
        await page.locator('span',{hasText:'Document details'}).click();

//Document details

        await page.locator('#poidCode').selectOption("Certificate of Registration Number issued by any other Competent Authority");
        await page.locator('#poaCode').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
        await page.locator('#proof_dob_code').selectOption("Certificate of Registration Number issued by Registrar of Co-op Society");
        await page.locator('#verifierName').fill("VAZE");
        await page.locator('#capacityVerifier').selectOption("Authorized Signatory");
        await page.locator('#verifierPlace').fill("MUMBAI");
        await page.waitForTimeout(3000);
        await page.locator('#submitFormSTM').click();

        await expect(page.locator('#reg_num_error')).toHaveText('Required field');
        
        await new Promise (()=> {});

})