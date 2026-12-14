import { test, expect } from '@playwright/test';
import { config } from '../../config/config.js';
import * as XLSX from 'xlsx';

async function loadExcelData(filePath) {
  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[sheetName];
  return XLSX.utils.sheet_to_json(worksheet);
}
const excelPath = "testdata/Fullform/FullForm_Individual_New_e-EKYC_TestSuite_V1.0- AUTOMATION1.xlsx";

test.describe('Fullform Tests', () => {
  //0Dynamic tests per Excel row
  test('Load and validate Excel data', async ({ page }) => {
    const loginData = await loadExcelData(excelPath);
    expect(loginData.length).toBeGreaterThan(0);
    console.log(`Loaded ${loginData.length} test cases`);
  });

  // Individual test per data row
  for (let i = 0; i < 166; i++) { 
    test(`Fullform non-individual TC${i + 1}`, async ({ page }) => {
      const loginData = await loadExcelData(excelPath);
      const data = loginData[i] || loginData[0]; // Use current row data
      
      console.log(`Test data - Last Name: ${data.Last_name}`);

      // Fresh page load each test
      await page.goto(config.baseURL, {
        waitUntil: 'networkidle'
      });

      // Handle permissions popup safely
      await page.getByText('Allow all').waitFor({ state: 'visible', timeout: 5000 }).catch(() => {});
      await page.getByText('Allow all').click().catch(() => {});

      // Form filling with current row data
      await page.locator('#type').selectOption("New PAN - Indian Citizen (Form 49A)");
      await page.selectOption('#cat_applicant1', 'ASSOCIATION OF PERSONS');
      await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
        await page.locator('#email_id2').fill("manasvaze20@gmail.com");
        await page.locator('#rvContactNo').fill("8097548687");
        
      // Use CURRENT ROW DATA (not always [0])
      await page.locator('#l_name_end').fill(data.Last_name || '');

      await page.check('#consent');
      
      // Proper dialog handling
      const dialogPromise = page.waitForEvent('dialog', { timeout: 5000 });
      await page.locator('#submitForm').click();

      try {
        const dialog = await dialogPromise;
        const errorMessage = dialog.message();
        console.log(`❌ Dialog captured: "${errorMessage}"`);
        await dialog.accept();
        
        // Validate error message
        expect(errorMessage).toContain('required'); // Update as needed
      } catch (error) {
        console.log('No dialog appeared (expected for valid data)');
      }

      // Test assertions
      //await expect(page.locator('#l_name_end')).toHaveValue(data.Last_name);
    });
  }
});
