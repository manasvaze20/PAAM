/**
 * TEST TEMPLATE - Use this template when creating new tests
 * 
 * This template demonstrates:
 * 1. Using Page Object Model (POM) for clean code
 * 2. Loading test data from Excel
 * 3. Recording test results back to Excel
 * 4. Capturing validation errors
 * 5. Generating test reports
 */

const { test, expect } = require("@playwright/test");
const PANApplicationForm = require("../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");

// ==================== CONFIGURATION ====================
// Point these to your test data Excel files
const INPUT_EXCEL_FILE = './testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx';
const OUTPUT_EXCEL_FILE = './output excel/Fullform/FullForm_Non_Individual_Results.xlsx';

// Initialize Excel manager
const dataManager = new ExcelTestDataManager(INPUT_EXCEL_FILE, OUTPUT_EXCEL_FILE);
let testData = [];

// ==================== SETUP ====================
test.beforeAll(() => {
  try {
    // Load all test cases from Excel
    testData = dataManager.loadTestData();
    console.log(`\n📊 Loaded ${testData.length} test cases`);
  } catch (error) {
    console.error(`❌ Failed to load test data: ${error.message}`);
    throw error;
  }
});

// ==================== TEST SUITE ====================
test.describe('Test Suite Name', () => {
  
  // Create a test for each row in Excel
  testData.forEach((row, index) => {
    test(`TC${index + 1} - ${row['Test_case_no']}`, async ({ page }) => {
      
      // Initialize result tracking
      let testResult = {
        status: 'FAIL',
        errorMessage: ''
      };

      try {
        // Initialize POM
        const form = new PANApplicationForm(page);
        
        // Convert Excel row to structured data
        const testDataObject = dataManager.buildTestDataObject(row);
        
        console.log(`\n🔄 Running TC${index + 1}: ${testDataObject.testCaseNo}`);

        // ============ YOUR TEST STEPS HERE ============
        
        // Step 1: Navigate
        await form.navigateToForm();
        console.log(`✅ Form loaded`);

        // Step 2: Handle permissions
        await form.handlePermissionDialog();

        // Step 3: Fill form fields
        await form.selectPANType(testDataObject.panType);
        await form.selectCategory(testDataObject.category);
        await form.fillLastName(testDataObject.lastName);
        await form.fillDateOfBirth(testDataObject.dob);
        await form.fillEmail(testDataObject.email);
        await form.fillMobileNumber(testDataObject.mobileNumber);
        await form.checkConsent();

        console.log(`✅ Form filled`);

        // Step 4: Submit and capture errors
        const errorPromise = form.captureFormErrors();
        await form.submitForm();
        const capturedError = await errorPromise;

        // Step 5: Evaluate result
        if (capturedError) {
          console.log(`❌ Test failed with error: ${capturedError}`);
          testResult.status = 'FAIL';
          testResult.errorMessage = capturedError;
        } else {
          console.log(`✅ Test passed`);
          testResult.status = 'PASS';
          testResult.errorMessage = '';
        }

        // ============ END OF TEST STEPS ============

      } catch (error) {
        // Handle unexpected errors
        console.error(`❌ Exception occurred: ${error.message}`);
        testResult.status = 'FAIL';
        testResult.errorMessage = error.message;
      }

      // Update Excel with result
      dataManager.updateTestResult(index, testResult);

      // Assert to mark test as PASS/FAIL in Playwright
      expect(testResult.status).toBe('PASS');
    });
  });
});

// ==================== CLEANUP ====================
test.afterAll(() => {
  try {
    // Write all results to Excel
    dataManager.writeResultsToExcel();
    
    // Print summary
    const summary = dataManager.getSummaryStatistics();
    console.log(`\n📊 EXECUTION SUMMARY`);
    console.log(`✅ Passed:  ${summary.passed}`);
    console.log(`❌ Failed:  ${summary.failed}`);
    console.log(`📋 Total:   ${summary.total}`);
    console.log(`📈 Rate:    ${summary.passPercentage}%`);
    console.log(`📁 Output:  ${OUTPUT_EXCEL_FILE}\n`);
    
  } catch (error) {
    console.error(`❌ Error during cleanup: ${error.message}`);
  }
});

/**
 * USEFUL POM METHODS:
 * 
 * Navigation:
 *   - form.navigateToForm()
 *   - form.handlePermissionDialog()
 * 
 * Basic Fields:
 *   - form.selectPANType(panType)
 *   - form.selectCategory(category)
 *   - form.fillLastName(lastName)
 *   - form.fillDateOfBirth(dob)
 *   - form.fillEmail(email)
 *   - form.fillMobileNumber(mobile)
 *   - form.checkConsent()
 * 
 * Addresses:
 *   - form.fillRegisteredAddress({ addr1, addr2, ... })
 *   - form.fillOperatingAddress({ addr1, addr2, ... })
 * 
 * Contact:
 *   - form.fillTelephoneDetails({ countryCode, areaSTDCode, landline, email })
 * 
 * Representative:
 *   - form.fillRepresentativeAuthority({ pan, aadhaar, firstName, address, telephone })
 * 
 * Submission:
 *   - form.captureFormErrors()  // Returns promise resolving to error message or null
 *   - form.submitForm()
 */
