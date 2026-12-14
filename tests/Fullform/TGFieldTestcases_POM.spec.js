const { test, expect } = require("@playwright/test");
const PANApplicationForm = require("../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");

// ==================== CONFIGURATION ====================
const INPUT_EXCEL_FILE = './testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx';

// If FILTER_FIELDS is set, suffix the results Excel file with the field name(s)
const FILTER_FIELDS = process.env.FILTER_FIELDS;
let OUTPUT_EXCEL_FILE = './output excel/Fullform/FullForm_Non_Individual_Results.xlsx';
if (FILTER_FIELDS && typeof FILTER_FIELDS === 'string' && FILTER_FIELDS.trim()) {
  const safeSuffix = FILTER_FIELDS
    .split(',')
    .map(s => s.trim())
    .join('_')
    .replace(/[^a-z0-9_]+/gi, '_')
    .replace(/^_+|_+$/g, '');
  if (safeSuffix) {
    OUTPUT_EXCEL_FILE = `./output excel/Fullform/FullForm_Non_Individual_Results_${safeSuffix}.xlsx`;
  }
}

// Initialize Excel data manager
const dataManager = new ExcelTestDataManager(INPUT_EXCEL_FILE, OUTPUT_EXCEL_FILE);
let testData = [];

// ==================== LOAD TEST DATA (synchronous) ====================
try {
  testData = dataManager.loadTestData();
  console.log(`\n📊 TEST SUITE INITIALIZED`);
  console.log(`📋 Total test cases: ${testData.length}`);
} catch (error) {
  console.error(`❌ Failed to load test data: ${error.message}`);
  throw error;
}

// ==================== MAIN TEST SUITE ====================
test.describe('NSDL PAN Application - Basic Form Flow', () => {
  
  // Test all cases with basic form submission
  testData.forEach((row, index) => {
    test(`TC${index + 1} - ${row['Test_case_no']}`, async ({ page }) => {
      let testResult = {
        status: 'FAIL',
        errorMessage: ''
      };

      try {
        // Initialize Page Object Model
        const form = new PANApplicationForm(page);
        
        // Build structured test data
        const testDataObject = dataManager.buildTestDataObject(row);
        
        console.log(`\n🔄 TC${index + 1}: ${testDataObject.testCaseNo}`);

        // GLOBAL DIALOG HANDLER - capture any dialog messages, take screenshot, and accept them
        let lastDialogMessage = null;
        page.on('dialog', async dialog => {
          try {
            lastDialogMessage = dialog.message();
            console.log(`🎯 Dialog captured: "${lastDialogMessage}"`);
            
            // Take screenshot of the error dialog
            await form.takeScreenshot(`TC${index + 1}-error-dialog`);
            
            await dialog.accept();
          } catch (dErr) {
            console.log('⚠️ Error handling dialog:', dErr.message);
          }
        });

        // Step 1: Navigate to form
        await form.navigateToForm();
        console.log(`✅ Page loaded: ${await form.getPageTitle()}`);

        // Step 2: Handle permissions
        await form.handlePermissionDialog();

        // Step 3: Fill basic applicant details
        console.log(`📝 Filling form...`);
        await form.selectPANType(testDataObject.panType);
        await form.selectCategory(testDataObject.category);
        await form.fillLastName(testDataObject.lastName);
        await form.fillDateOfBirth(testDataObject.dob);

        // Wait and check if dialog error appears after DOB Tab (from global handler)
        await page.waitForTimeout(500);
        if (lastDialogMessage) {
          const msg = `Dialog: ${lastDialogMessage}`;
          console.log(`❌ TC${index + 1} FAILED on DOB tab - ${msg}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'dialog-dob-tab');
          testResult.status = 'FAIL';
          testResult.errorMessage = msg;
          dataManager.updateTestResult(index, testResult);
          expect(msg).toBeNull();
          return;
        }

        // If no dialog, check for inline errors that may appear on Tab after DOB
        const inlineErrAfterDOB = await form.captureInlineErrors(500);
        if (inlineErrAfterDOB) {
          const msg = `Inline: ${inlineErrAfterDOB}`;
          console.log(`❌ TC${index + 1} FAILED on DOB tab - ${msg}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'inline-dob-tab');
          testResult.status = 'FAIL';
          testResult.errorMessage = msg;
          dataManager.updateTestResult(index, testResult);
          expect(msg).toBeNull();
          return;
        }

        await form.fillEmail(testDataObject.email);
        await form.fillMobileNumber(testDataObject.mobileNumber);
        await form.checkConsent();

        // Step 4: Submit and capture dialog-based errors
        console.log(`📤 Submitting form...`);
        lastDialogMessage = null;
        await form.submitForm();
        await page.waitForTimeout(1500);  // Longer wait for dialogs to appear
        let capturedError = lastDialogMessage ? `Dialog: ${lastDialogMessage}` : null;

        // If no dialog, check inline errors shown in the page (e.g., validation messages)
        if (!capturedError) {
          const inlineAfterSubmit = await form.captureInlineErrors(500);
          if (inlineAfterSubmit) capturedError = `Inline: ${inlineAfterSubmit}`;
        }

        if (capturedError) {
          console.log(`❌ FAILED - Error: ${capturedError}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-submit');
          testResult.status = 'FAIL';
          testResult.errorMessage = capturedError;
        } else {
          console.log(`✅ PASSED - Form submitted successfully`);
          testResult.status = 'PASS';
          testResult.errorMessage = '';
        }

        dataManager.updateTestResult(index, testResult);

      } catch (error) {
        console.error(`❌ EXCEPTION: ${error.message}`);
        testResult.status = 'FAIL';
        testResult.errorMessage = error.message;
        dataManager.updateTestResult(index, testResult);
      }

      // Assert result
      expect(testResult.status).toBe('PASS');
    });
  });
});

// ==================== REPORTING ====================
test.afterAll(() => {
  try {
    dataManager.writeResultsToExcel();
    
    const summary = dataManager.getSummaryStatistics();
    console.log(`\n📊 SUMMARY`);
    console.log(`✅ Passed: ${summary.passed} | ❌ Failed: ${summary.failed} | 📋 Total: ${summary.total}`);
    console.log(`📁 Results: ${OUTPUT_EXCEL_FILE}`);
    
  } catch (error) {
    console.error(`❌ Error: ${error.message}`);
  }
});
