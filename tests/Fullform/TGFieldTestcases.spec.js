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
    await page.fill('#l_name_end',lastName);
    await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
    //await page.locator('#date_of_birth_reg').fill(data.DateOfBirth || "08/02/1993").then(() => page.keyboard.press('Tab'));
    //page.keyboard.press('Tab')
    await page.fill('#email_id2', Email_ID);
    await page.fill('#rvContactNo', Mobile_no);
    await page.check('#consent');
    await page.locator('#submitForm').click();
    console.log(srno, panTypeValue, category,lastName, Mobile_no, Email_ID);
  }

});
