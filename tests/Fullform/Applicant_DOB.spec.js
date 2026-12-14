import { test, expect } from '@playwright/test';
import { config } from '../../config/config.js';
import * as XLSX from 'xlsx';
import * as path from 'path';

const excelPath = "testdata/Fullform/FullForm_Individual_New_e-EKYC_TestSuite_V1.0- AUTOMATION1.xlsx";
const outputPath = "output excel/Fullform/FullForm_Individual_Results_with_Errors.xlsx";

async function loadExcelData(filePath) {
  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0];
  return XLSX.utils.sheet_to_json(workbook.Sheets[sheetName]);
}

async function updateExcelWithError(rowIndex, errorMessage, inputFile, outputFile) {
  const workbook = XLSX.readFile(inputFile);
  const sheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[sheetName];
  const jsonData = XLSX.utils.sheet_to_json(worksheet);
  
  jsonData[rowIndex]['ActualError'] = errorMessage;
  
  const newWorksheet = XLSX.utils.json_to_sheet(jsonData);
  const newWorkbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(newWorkbook, newWorksheet, sheetName);
  XLSX.writeFile(newWorkbook, outputFile);
  
  console.log(`✅ Row ${rowIndex + 1}: "${errorMessage}" → WRITTEN TO EXCEL`);
}

test.describe('Fullform Tests with Error Reporting', () => {
  let testData = [];

  test.beforeAll(async () => {
    testData = await loadExcelData(excelPath);
    expect(testData.length).toBeGreaterThan(167); // Need rows 166-167
    console.log(`✅ Loaded ${testData.length} test cases`);
  });

  for (let i = 175; i < 180; i++) {
    test(`TC${i + 1} - ${testData[i]?.TC_ID || 'Test Case'}`, async ({ page }) => {
      const data = testData[i];
      
      let capturedError = null;

      // SINGLE DIALOG HANDLER - Handles ALL dialogs
      page.on('dialog', async dialog => {
        capturedError = dialog.message(); // Capture error
        console.log(`🎯 TC${i + 1} CAPTURED: "${capturedError}"`);
        
        // ✅ WRITE TO EXCEL
        await updateExcelWithError(i, capturedError, excelPath, outputPath);
        
        // Assert expected error
        if (data.expectedError) {
          expect(capturedError).toBe(data.expectedError);
        }
        
        await dialog.accept();
      });

      // Fresh page load
      await page.goto(config.baseURL, {
        waitUntil: 'networkidle'
      });

      // Handle permissions
      await page.getByText('Allow all').click().catch(() => {});

      // Form filling - Fixed applicant type for Individual
      await page.locator('#type').selectOption("New PAN - Indian Citizen (Form 49A)");
      await page.locator('#cat_applicant1').selectOption('ASSOCIATION OF PERSONS');
      await page.locator('#l_name_end').fill(data.Last_name || "VAZE");
      await page.locator('#date_of_birth_reg').fill(data.DOB || '').then(() => page.keyboard.press('Tab'));
      await page.locator('#email_id2').fill(data.Email || "manasvaze20@gmail.com");
      await page.locator('#rvContactNo').fill(data.ContactNo || "8097548687");
      await page.check('#consent');

      //  SIMPLIFIED - No duplicate handling
      await page.locator('#submitForm').click();
      
      // Wait & verify result
      await page.waitForTimeout(2000);
      
      if (capturedError) {
        console.log(` TC${i + 1}: "${capturedError}" (handled)`);
      } else {
        console.log(`TC${i + 1}: No dialog - PASSED`);
      }
    });
  }
});
