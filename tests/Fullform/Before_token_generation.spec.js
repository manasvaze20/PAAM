import { test, expect } from '@playwright/test';
import { config } from '../../config/config.js';
import * as XLSX from 'xlsx';


  const excelPath = "testdata/Fullform/FullForm_Individual_New_e-EKYC_TestSuite_V1.0- AUTOMATION1.xlsx";
  
  // Read the workbook
  const workbook = XLSX.readFile(excelPath);
  
  // Get first sheet name and worksheet
  const sheetName = workbook.SheetNames[0];  // Fixed: sheetName (singular)
  const worksheet = workbook.Sheets[sheetName];  // Fixed: quoted string
  
  // Convert to JSON
  const loginData = XLSX.utils.sheet_to_json(worksheet);
  
  //console.log('Sheet data:', loginData);  // Fixed: log actual data
  //console.log('Sheet name:', sheetName);
    console.log(loginData[0].Last_name)

    test('Fullform non-individual', async ({page}) =>
{
        await page.goto(config.baseURL)
        console.log(await page.title());
        await page.getByText('Allow all').click();
        await page.locator('#type').selectOption("New PAN - Indian Citizen (Form 49A)");
        await page.selectOption('#cat_applicant1','ASSOCIATION OF PERSONS');
        await page.locator('#l_name_end').fill(loginData[0].Last_name);
    const dialogPromise = page.waitForEvent('dialog');
        await page.check('#consent');
        await page.locator('#submitForm').click();

        // const dialog = await dialogPromise;
        // const errorMessage = dialog.message();
        //console.log(`❌ Error Popup: ${errorMessage}`);
});
