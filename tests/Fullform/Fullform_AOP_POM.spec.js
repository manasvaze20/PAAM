const { test, expect } = require("@playwright/test");
const PANApplicationForm = require("../../pages/Fullform/PANApplicationForm");
const ExcelTestDataManager = require("../../pages/Fullform/ExcelTestDataManager");
const crypto = require("crypto");

// ==================== CONFIGURATION ====================
const INPUT_EXCEL_FILE = './testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx';

// If FILTER_FIELDS is set, suffix the results Excel file with the field name(s)
const FILTER_FIELDS = process.env.FILTER_FIELDS;
let OUTPUT_EXCEL_FILE = './output excel/Fullform/FullForm_Non_Individual_AOP_Results.xlsx';
if (FILTER_FIELDS && typeof FILTER_FIELDS === 'string' && FILTER_FIELDS.trim()) {
  let safeSuffix = FILTER_FIELDS
    .split(',')
    .map(s => s.trim())
    .join('_')
    .replace(/[^a-z0-9_]+/gi, '_')
    .replace(/^_+|_+$/g, '');

  // Avoid Windows path-length issues when many fields are supplied by
  // shortening very long suffixes to a compact hash-based token.
  if (safeSuffix && safeSuffix.length > 60) {
    const hash = crypto
      .createHash('md5')
      .update(FILTER_FIELDS)
      .digest('hex')
      .slice(0, 8);
    safeSuffix = `${safeSuffix.split('_')[0] || 'Fields'}_${hash}`;
  }

  if (safeSuffix) {
    OUTPUT_EXCEL_FILE = `./output excel/Fullform/FullForm_Non_Individual_AOP_Results_${safeSuffix}.xlsx`;
  }
}

// Initialize Excel data manager
const dataManager = new ExcelTestDataManager(INPUT_EXCEL_FILE, OUTPUT_EXCEL_FILE);
let testData = [];

// ==================== LOAD TEST DATA (synchronous) ====================
try {
  const rawData = dataManager.loadTestData();

  // Attach original Excel row index to each row so we can
  // correctly update the right record even after filtering.
  testData = rawData.map((row, idx) => ({ ...row, __rowIndex: idx }));

  // If FILTER_FIELDS env var is set, only keep rows where the 'Field' column matches
  if (FILTER_FIELDS && typeof FILTER_FIELDS === 'string' && FILTER_FIELDS.trim()) {
    const wanted = FILTER_FIELDS.split(',').map(s => s.trim());
    const originalCount = testData.length;
    testData = testData.filter(r => wanted.includes((r['Field'] || '').toString().trim()));
    console.log(`🔎 FILTER: keeping ${testData.length} of ${originalCount} rows for fields: ${wanted.join(', ')}`);
  }
  console.log(`\n📊 TEST SUITE INITIALIZED`);
  console.log(`📋 Total test cases: ${testData.length}`);
} catch (error) {
  console.error(`❌ Failed to load test data: ${error.message}`);
  throw error;
}

// ==================== MAIN TEST SUITE ====================
test.describe('NSDL PAN Application - Non-Individual (AOP) Form Automation', () => {
  
  // Test all cases
  testData.forEach((row, index) => {
    test(`TC${index + 1} - ${row['Test_case_no'] || 'Test Case'} - ${row['PanType'] || 'Unknown'}`, async ({ page }) => {
      let testResult = {
        status: 'FAIL',
        errorMessage: ''
      };

      // Original Excel row index (used for updating results)
      const excelRowIndex = typeof row.__rowIndex === 'number' ? row.__rowIndex : index;

      // Helper: safely close the page when a test case is finished (pass or fail)
      const closePageIfOpen = async () => {
        try {
          if (!page.isClosed()) {
            await page.close();
          }
        } catch (closeErr) {
          console.log(`⚠️ Error while closing page: ${closeErr.message}`);
        }
      };

      // Field under test for this row (from Excel 'Field' column)
      const currentFieldName = (row['Field'] || '').toString().trim();
      const isCurrentFieldOneOf = (names) => names.includes(currentFieldName);

      try {
        // Initialize Page Object Model
        const form = new PANApplicationForm(page);

        // Build structured test data
        const testDataObject = dataManager.buildTestDataObject(row);

        // GLOBAL DIALOG HANDLER - captures all dialog messages as they appear and takes screenshots
        let lastDialogMessage = null;
        page.on('dialog', async dialog => {
          try {
            const message = dialog.message();

            // Some dialogs are informational only and should NOT
            // influence test pass/fail status. Explicitly ignore
            // those by not updating lastDialogMessage.
            if (message && message.trim() === 'Kindly save your details to avoid data lose') {
              console.log(`ℹ️ Ignoring non-blocking dialog: "${message}"`);
              await dialog.accept();
              return;
            }

            lastDialogMessage = message;
            console.log(`🎯 Dialog captured: "${lastDialogMessage}"`);
            
            // Take screenshot of the error dialog
            await form.takeScreenshot(`TC${index + 1}-error-dialog`);
            
            await dialog.accept();
          } catch (dErr) {
            console.log('⚠️ Error handling dialog:', dErr.message);
          }
        });

        console.log(`\n🔄 Executing TC${index + 1}: ${testDataObject.testCaseNo}`);

        // ==================== STEP 1: NAVIGATE & PERMISSION ====================
        await form.navigateToForm();
        const pageTitle = await form.getPageTitle();
        console.log(`✅ Page Loaded: ${pageTitle}`);

        await form.handlePermissionDialog();
        console.log(`✅ Permission dialog handled`);

        // ==================== STEP 2: BASIC APPLICANT DETAILS ====================
        console.log(`📝 Filling basic applicant details...`);
        
        await form.selectPANType(testDataObject.panType);
        console.log(`  ✓ PAN Type: ${testDataObject.panType}`);

        await form.selectCategory(testDataObject.category);
        console.log(`  ✓ Category: ${testDataObject.category}`);

        await form.fillLastName(testDataObject.lastName);
        console.log(`  ✓ Last Name: ${testDataObject.lastName}`);

        await form.fillDateOfBirth(testDataObject.dob);
        console.log(`  ✓ DOB: ${testDataObject.dob}`);

        // Wait and check if dialog error appears after DOB Tab (from global handler)
        await page.waitForTimeout(500);
        if (lastDialogMessage) {
          const msg = `Dialog: ${lastDialogMessage}`;
          console.log(`❌ TC${index + 1} FAILED on DOB tab - ${msg}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'dialog-dob-tab');
          // Field-level validation error: expected outcome -> mark test as PASS
          testResult.status = 'PASS';
          testResult.errorMessage = msg;
          dataManager.updateTestResult(excelRowIndex, testResult);
          await closePageIfOpen();
          return;
        }

        // If no dialog, check for inline errors that may appear on Tab after DOB
        const inlineErrAfterDOB = await form.captureInlineErrors(500);
        if (inlineErrAfterDOB) {
          const msg = `Inline: ${inlineErrAfterDOB}`;
          console.log(`❌ TC${index + 1} FAILED on DOB tab - ${msg}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'inline-dob-tab');
          testResult.status = 'PASS';
          testResult.errorMessage = msg;
          dataManager.updateTestResult(excelRowIndex, testResult);
          await closePageIfOpen();
          return;
        }

        await form.fillEmail(testDataObject.email);
        console.log(`  ✓ Email: ${testDataObject.email}`);

        await form.fillMobileNumber(testDataObject.mobileNumber);
        console.log(`  ✓ Mobile: ${testDataObject.mobileNumber}`);

        if (testDataObject.consent) {
          await form.checkConsent();
          console.log(`  ✓ Consent checked`);
        } else {
          console.log(`  - Consent not required for this row`);
        }

        // ==================== STEP 3: CAPTURE ERRORS & SUBMIT ====================
        console.log(`📤 Submitting basic form...`);
        
        // Clear any previous dialog message and submit form
        lastDialogMessage = null;
        await form.submitForm();
        // Wait longer to allow dialog handler to capture any dialog that appears
        await page.waitForTimeout(1500);

        let capturedError = lastDialogMessage ? `Dialog: ${lastDialogMessage}` : null;

        // If no dialog, check inline errors shown in the page (e.g., validation messages)
        if (!capturedError) {
          const inlineAfterSubmit = await form.captureInlineErrors(500);
          if (inlineAfterSubmit) capturedError = `Inline: ${inlineAfterSubmit}`;
        }

        if (capturedError) {
          console.log(`❌ TC${index + 1} FAILED - Error: ${capturedError}`);
          await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-basic-submit');
          // Basic-form level validation is not tied to the specific
          // mapped fields (Communication/RA/Telephone). Treat as FAIL
          // so that bad setup data is visible.
          testResult.status = 'FAIL';
          testResult.errorMessage = capturedError;

          dataManager.updateTestResult(excelRowIndex, testResult);
          await closePageIfOpen();
          throw new Error(capturedError);
        } else {
          console.log(`✅ TC${index + 1} Basic form submitted successfully`);

          // ==================== STEP 4: CONTINUE TO PAN APPLICATION FORM ====================
          console.log(`🔐 Continuing to PAN application form...`);
          
          try {
            // After basic contact details are submitted, the application
            // may show either:
            //   1) A token confirmation page with a "Continue" button
            //      (id="submitForm" and text containing "Continue"), or
            //   2) The older flow with an explicit NewToken button.
            // First, handle the new confirmation page, then fall back
            // to the legacy token-selection behaviour if needed.

            // Give the page a brief moment to settle after submission
            await form.waitForPageLoad(2000);

            let handledTokenNavigation = false;

            // Newer flow: token confirmation page with "Continue" button
            if (await form.exists('#submitForm')) {
              let btnText = '';
              try {
                btnText = (await page.textContent('#submitForm')) || '';
                btnText = btnText.trim();
              } catch (_) {}

              if (btnText.toLowerCase().includes('continue')) {
                console.log('  ℹ️ Detected token confirmation "Continue" button, clicking...');
                await form.submitForm();
                console.log('  ✓ Continue button clicked');
                handledTokenNavigation = true;
              }
            }

            // Legacy flow: explicit NewToken button
            if (!handledTokenNavigation && await form.exists('#NewToken')) {
              console.log('  ℹ️ Detected token selection page, clicking "Continue with new Token"...');
              await form.selectTokenOption('new');
              console.log('  ✓ "Continue with new Token" clicked');
              handledTokenNavigation = true;
            }

            if (!handledTokenNavigation) {
              console.log('  ℹ️ No token confirmation or token selection controls detected; continuing without extra click.');
            }

            await form.waitForPageLoad();

            // ==================== STEP 5: APPLICANT DETAILS ====================
            console.log(`📋 Filling applicant details...`);

            // In some environments, an additional intermediate page is
            // shown after token selection that only has a single
            // "Continue" button (id="submitForm") and does not yet
            // display the applicant detail controls such as the ePAN
            // checkbox (#appli_epan_op1_y). If we are on that page,
            // click the Continue button first to reach the actual
            // applicant details form.
            const hasEpanCheckbox = await form.exists('#appli_epan_op1_y');
            if (!hasEpanCheckbox && await form.exists('#submitForm')) {
              let continueText = '';
              try {
                continueText = (await page.textContent('#submitForm')) || '';
                continueText = continueText.trim();
              } catch (_) {}

              if (continueText.toLowerCase().includes('continue')) {
                console.log('  ℹ️ Intermediate "Continue" page detected before applicant details, clicking...');
                await form.submitForm();
                await form.waitForPageLoad(2000);
              }
            }

            await form.fillApplicantDetails({
              eVerification: true,
              category: testDataObject.category,
              epan: true,
              regNumber: testDataObject.regNumber
            });
            console.log(`  ✓ Applicant details filled`);

            // ==================== STEP 6: CONTACT & OTHER DETAILS ====================
            console.log(`📞 Filling contact and other details...`);

            // Clear any previous dialog so we only capture
            // errors that occur while filling contact details.
            lastDialogMessage = null;

            await form.fillContactAndOtherDetails({
              incomeCheckbox: testDataObject.incomeCheckbox,
              addCommCheckbox: testDataObject.addComm
            });
            console.log(`  ✓ Contact details filled`);

            // After contact details, handle any dialog/inline
            // validation errors. For the "Communication Same"
            // field, the requirement is: as soon as an error
            // dialog is captured and written to Excel, stop this
            // test case and move to the next, keeping the rest
            // of the flow unchanged for other fields.
            await page.waitForTimeout(800);
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ TC${index + 1} FAILED on contact details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-contact-details');

              if (currentFieldName === 'Communication Same') {
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            const inlineContactError = await form.captureInlineErrors(500);
            if (inlineContactError) {
              const msg = `Inline: ${inlineContactError}`;
              console.log(`❌ TC${index + 1} FIELD VALIDATION on contact details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'inline-error-contact-details');

              if (currentFieldName === 'Communication Same') {
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            // ==================== STEP 7: REGISTERED OFFICE ADDRESS ====================
            console.log(`🏢 Filling registered office address...`);
            
            lastDialogMessage = null;
            await form.fillRegisteredAddress(testDataObject.regAddress);
            
            // Wait and check for any dialog errors after registered address
            await page.waitForTimeout(800);
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ TC${index + 1} FAILED on registered address - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-reg-address');
              const commFields = [
                'Communication Flat',
                'Communication Building',
                'Communication Road',
                'Communication Area',
                'Communication City',
                'Communication PIN Code',
                'Communication Zip Code'
              ];
              if (isCurrentFieldOneOf(commFields)) {
                // Field-level validation for one of the Communication address
                // fields under test: treat as PASS and stop this case.
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              // Otherwise this is an unexpected failure for non-Communication
              // field tests: mark FAIL and stop the suite for this case.
              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            // Inline validation errors for Communication address fields
            const inlineCommError = await form.captureInlineErrors(500);
            if (inlineCommError) {
              const msg = `Inline: ${inlineCommError}`;
              console.log(`❌ TC${index + 1} FIELD VALIDATION on registered address - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'inline-error-reg-address');
              const commFields = [
                'Communication Flat',
                'Communication Building',
                'Communication Road',
                'Communication Area',
                'Communication City',
                'Communication PIN Code',
                'Communication Zip Code'
              ];
              if (isCurrentFieldOneOf(commFields)) {
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }
            
            console.log(`  ✓ Registered address filled`);

            // If this row is specifically for one of the Communication
            // address fields and no error has appeared, then the field
            // accepted the data. Always mirror the Landline Number
            // behaviour by marking PASS and stopping this case instead
            // of continuing to later sections which are not under test.
            const commFields = [
              'Communication Flat',
              'Communication Building',
              'Communication Road',
              'Communication Area',
              'Communication City',
              'Communication PIN Code',
              'Communication Zip Code'
            ];
            if (isCurrentFieldOneOf(commFields)) {
              console.log(`✅ TC${index + 1} ${currentFieldName} field accepts the data`);
              testResult.status = 'PASS';
              testResult.errorMessage = 'Field accepts the data';
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              return;
            }

            // ==================== STEP 8: OPERATING ADDRESS ====================
            console.log(`🏭 Filling operating address...`);
            
            lastDialogMessage = null;
            await form.fillOperatingAddress(testDataObject.opAddress);
            
            // Wait and check for any dialog errors after operating address
            await page.waitForTimeout(800);
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ TC${index + 1} FAILED on operating address - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-op-address');
              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }
            
            console.log(`  ✓ Operating address filled`);

            // ==================== STEP 9: TELEPHONE DETAILS ====================
            console.log(`☎️ Filling telephone details...`);
            
            // Reset dialog capture
            lastDialogMessage = null;
            await form.fillTelephoneDetails(testDataObject.telephone);
            
            // Wait and check for any dialog errors after telephone fields
            await page.waitForTimeout(800);
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ TC${index + 1} FAILED on telephone details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-telephone');
              // Field-level validation error on telephone (e.g., Landline Number)
              // is treated as expected behaviour -> mark test as PASS
              testResult.status = 'PASS';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              return;
            }

            // Also check for inline validation errors after telephone fields
            const inlineTelError = await form.captureInlineErrors(500);
            if (inlineTelError) {
              const msg = `Inline: ${inlineTelError}`;
              console.log(`❌ TC${index + 1} FIELD VALIDATION on telephone details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'inline-error-telephone');
              testResult.status = 'PASS';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              return;
            }

            // If this row is specifically for the Landline Number field and
            // no error has appeared, then the field accepted the data.
            // Mark as PASS and stop this test case here instead of continuing
            // to RA/final submission.
            if (FILTER_FIELDS && currentFieldName === 'Landline Number') {
              console.log(`✅ TC${index + 1} Landline Number field accepts the data`);
              testResult.status = 'PASS';
              testResult.errorMessage = 'Field accepts the data';
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              return;
            }

            console.log(`  ✓ Telephone details filled`);

            // ==================== STEP 10: REPRESENTATIVE AUTHORITY ====================
            console.log(`👤 Filling representative authority details...`);

            // Special handling for RA_PAN field-focused tests: for rows where
            // Field === 'RA_PAN', the requirement is to exercise only the PAN
            // textbox validation (fill then Tab) and stop the test case right
            // after checking for dialog/inline errors, without running the
            // rest of the RA logic.
            if (FILTER_FIELDS && currentFieldName === 'RA_PAN') {
              try {
                lastDialogMessage = null;

                // Ensure the "Appointing Authorized Representative" option
                // and the RA PAN document type radio are checked.
                try {
                  await page.locator('#rep_ase_yes').check({ timeout: 2000 }).catch(() => {});
                } catch (_) {}
                try {
                  await page.locator('#ra_pan_Id').check({ timeout: 2000 }).catch(() => {});
                } catch (_) {}

                const raPanValue = (
                  testDataObject.ra && testDataObject.ra.pan
                ) || row['RA_PAN'] || '';
                console.log(`  ℹ️ RA_PAN test value: '${raPanValue}'`);

                if (raPanValue) {
                  const raPanSelector = '#representativePan_Id, #ra_pan_input, input[name="rvRaPan"], #RA_PAN';
                  const raPanField = page.locator(raPanSelector).first();
                  await raPanField.fill(String(raPanValue));
                  await page.keyboard.press('Tab');
                }

                // Wait for any dialog triggered by the Tab
                await page.waitForTimeout(800);

                if (lastDialogMessage) {
                  const msg = `Dialog: ${lastDialogMessage}`;
                  console.log(`❌ TC${index + 1} FIELD VALIDATION on RA_PAN - ${msg}`);
                  await form.captureScreenshot(testDataObject.testCaseNo, 'dialog-ra-pan');
                  testResult.status = 'PASS';
                  testResult.errorMessage = msg;
                  dataManager.updateTestResult(excelRowIndex, testResult);
                  await closePageIfOpen();
                  return;
                }

                const inlineRaPanError = await form.captureInlineErrors(500);
                if (inlineRaPanError) {
                  const msg = `Inline: ${inlineRaPanError}`;
                  console.log(`❌ TC${index + 1} FIELD VALIDATION on RA_PAN - ${msg}`);
                  await form.captureScreenshot(testDataObject.testCaseNo, 'inline-ra-pan');
                  testResult.status = 'PASS';
                  testResult.errorMessage = msg;
                  dataManager.updateTestResult(excelRowIndex, testResult);
                  await closePageIfOpen();
                  return;
                }

                // No validation error appeared: RA_PAN accepted the data
                console.log(`✅ TC${index + 1} RA_PAN field accepts the data`);
                testResult.status = 'PASS';
                testResult.errorMessage = 'Field accepts the data';
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              } catch (e) {
                console.log('⚠️ RA_PAN field-specific handling failed:', e.message);
                testResult.status = 'FAIL';
                testResult.errorMessage = e.message;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                throw e;
              }
            }

            // Reset dialog capture for general RA flows
            lastDialogMessage = null;
            await form.fillRepresentativeAuthority(testDataObject.ra);

            // For RA_Area / STD Code we want to be absolutely sure that
            // the validation tied to Tab on the RA STD Code textbox is
            // exercised. Re-focus that field, re-enter the Excel value,
            // and press Tab explicitly here in the spec.
            if (currentFieldName === 'RA_Area / STD Code') {
              try {
                const raStdValue = (
                  testDataObject.ra &&
                  testDataObject.ra.telephone &&
                  testDataObject.ra.telephone.areaSTDCode
                ) || '';
                console.log(`  ℹ️ RA_Area / STD Code test value: '${raStdValue}'`);
                if (raStdValue) {
                  const raStdSelector = '#ra_std_code_Id, #ra_area_std, input[name="rvRaStdCode"], input[id*="ra_std_code"]';
                  const raStdField = page.locator(raStdSelector).first();
                  await raStdField.fill(String(raStdValue));
                  await page.keyboard.press('Tab');
                }
              } catch (e) {
                console.log('⚠️ Explicit RA_Area / STD Code Tab handling failed (non-blocking):', e.message);
              }
            }
            
            // Wait and check for any dialog errors after RA fields
            await page.waitForTimeout(800);
            if (lastDialogMessage) {
              const msg = `Dialog: ${lastDialogMessage}`;
              console.log(`❌ TC${index + 1} FAILED on RA details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-ra-details');
              const raFields = [
                // Core RA address and telephone fields
                'RA_Flat',
                'RA_Building',
                'RA_Road',
                'RA_Area',
                'RA_City',
                'RA_PIN Code',
                'RA Landline Number',
                'RA_Landline Number',
                'RA_Area / STD Code',
                'RA_Last Name',
                // Office address combinations
                'RA_Office Flat & Office Building',
                'RA_Office Flat & Office Area',
                'RA_Office Building & Office Road',
                'RA_Office Building & Office Area',
                'RA_Office Road & Office Area',
                // Legacy labels still present in some sheets
                'Representative Assessee- Last Name',
                'Representative Assessee Flat',
                'Representative Assessee Building',
                'Representative Assessee Road'
              ];
              if (isCurrentFieldOneOf(raFields)) {
                // RA-level field validation for the field under test:
                // mark PASS and stop this case.
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            // Inline validation errors for RA fields
            const inlineRaError = await form.captureInlineErrors(500);
            if (inlineRaError) {
              const msg = `Inline: ${inlineRaError}`;
              console.log(`❌ TC${index + 1} FIELD VALIDATION on RA details - ${msg}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'inline-error-ra-details');
              const raFields = [
                'RA_Flat',
                'RA_Building',
                'RA_Road',
                'RA_Area',
                'RA_City',
                'RA_PIN Code',
                'RA Landline Number',
                'RA_Landline Number',
                'RA_Area / STD Code',
                'RA_Last Name',
                'RA_Office Flat & Office Building',
                'RA_Office Flat & Office Area',
                'RA_Office Building & Office Road',
                'RA_Office Building & Office Area',
                'RA_Office Road & Office Area',
                'Representative Assessee- Last Name',
                'Representative Assessee Flat',
                'Representative Assessee Building',
                'Representative Assessee Road'
              ];
              if (isCurrentFieldOneOf(raFields)) {
                testResult.status = 'PASS';
                testResult.errorMessage = msg;
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }

              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            console.log(`  ✓ RA details filled`);

            // For RA_Area / STD Code negative tests, the expectation is that
            // entering an invalid value (e.g. alphabets) MUST trigger a
            // validation error on Tab. If we reach this point with
            // FILTER_FIELDS targeting RA_Area / STD Code and no dialog/inline
            // error has been captured, treat this as a functional failure
            // instead of "field accepts the data".
            if (FILTER_FIELDS && currentFieldName === 'RA_Area / STD Code') {
              const msg = 'Expected validation error for RA_Area / STD Code but none was shown';
              console.log(`❌ TC${index + 1} FAILED - ${msg}`);
              testResult.status = 'FAIL';
              testResult.errorMessage = msg;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(msg);
            }

            // If this row is specifically for RA_Last Name, RA_Flat,
            // RA_Building, RA_Road or RA_Area and no error has
            // appeared in the RA section, mirror the Communication
            // Flat semantics by treating that as "field accepts the
            // data" and exiting the test case here instead of
            // proceeding to final submission. This ensures TC_341–TC_360
            // (RA_Building, RA_Road, RA_Area) behave like dedicated
            // field-level tests regardless of FILTER_FIELDS.
            const raAlwaysEarlyExitFields = [
              'RA_Last Name',
              'Representative Assessee- Last Name',
              'RA_Flat',
              'Representative Assessee Flat',
              'RA_Building',
              'Representative Assessee Building',
              'RA_Road',
              'Representative Assessee Road',
              'RA_Area'
            ];
            if (isCurrentFieldOneOf(raAlwaysEarlyExitFields)) {
              console.log(`✅ TC${index + 1} ${currentFieldName} field accepts the data`);
              testResult.status = 'PASS';
              testResult.errorMessage = 'Field accepts the data';
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              return;
            }

            // If this row is specifically for one of the other RA fields and
            // no error has appeared, mirror the Landline Number semantics by
            // treating that as "field accepts the data" and stopping this
            // case instead of executing final submission logic when
            // FILTER_FIELDS is targeting those RA fields.
            if (FILTER_FIELDS) {
              const raFields = [
                'RA_Flat',
                'RA_Building',
                'RA_Road',
                'RA_Area',
                'RA_City',
                'RA_PIN Code',
                'RA Landline Number',
                'RA_Landline Number',
                'RA_Office Flat & Office Building',
                'RA_Office Flat & Office Area',
                'RA_Office Building & Office Road',
                'RA_Office Building & Office Area',
                'RA_Office Road & Office Area',
                'Representative Assessee Flat',
                'Representative Assessee Building',
                'Representative Assessee Road'
              ];
              if (isCurrentFieldOneOf(raFields)) {
                console.log(`✅ TC${index + 1} ${currentFieldName} field accepts the data`);
                testResult.status = 'PASS';
                testResult.errorMessage = 'Field accepts the data';
                dataManager.updateTestResult(excelRowIndex, testResult);
                await closePageIfOpen();
                return;
              }
            }

            // ==================== STEP 11: FINAL SUBMISSION ====================
            console.log(`📤 Submitting final form...`);
            
            // Clear previous dialog and submit final form
            lastDialogMessage = null;
            await form.submitForm();
            await page.waitForTimeout(1500);  // Longer wait for dialogs to appear
            let finalError = lastDialogMessage ? `Dialog: ${lastDialogMessage}` : null;

            if (!finalError) {
              const inlineAfterFinal = await form.captureInlineErrors(500);
              if (inlineAfterFinal) finalError = `Inline: ${inlineAfterFinal}`;
            }

            if (finalError) {
              console.log(`❌ TC${index + 1} FAILED at final submission - Error: ${finalError}`);
              await form.captureScreenshot(testDataObject.testCaseNo, 'error-on-final-submit');
              testResult.status = 'FAIL';
              testResult.errorMessage = finalError;
              dataManager.updateTestResult(excelRowIndex, testResult);
              await closePageIfOpen();
              throw new Error(finalError);
            } else {
              // No dialog or inline error for this row: field(s) accepted the data
              console.log(`✅ TC${index + 1} PASSED - Field accepts the data`);
              testResult.status = 'PASS';
              testResult.errorMessage = 'Field accepts the data';
            }

            dataManager.updateTestResult(excelRowIndex, testResult);

          } catch (innerError) {
            console.log(`⚠️ TC${index + 1} - Error during form filling: ${innerError.message}`);
            testResult.status = 'FAIL';
            testResult.errorMessage = innerError.message;
            dataManager.updateTestResult(excelRowIndex, testResult);
            await closePageIfOpen();
            throw innerError;
          }
        }

      } catch (error) {
        console.error(`❌ TC${index + 1} FAILED - Exception: ${error.message}`);
        testResult.status = 'FAIL';
        testResult.errorMessage = error.message;
        dataManager.updateTestResult(excelRowIndex, testResult);
        await closePageIfOpen();
        throw error;
      }
    });
  });
});

// Flush results to Excel after each test so that
// already-executed cases are persisted even if a long
// run is interrupted part-way through.
test.afterEach(async () => {
  try {
    await dataManager.writeResultsToExcel();
  } catch (e) {
    console.error(`⚠️ Error writing incremental results: ${e.message}`);
  }
});

// ==================== CLEANUP & REPORTING ====================
test.afterAll(() => {
  try {
    // Ensure all results are flushed to Excel first
    dataManager.writeResultsToExcel();

    // Build a summary that reflects ONLY the rows that were in-scope
    // for this run (i.e. respects FILTER_FIELDS when set), so that the
    // "Not Executed" count is not inflated by unrelated test cases.
    const allRows = dataManager.getAllTestData();
    let scopedRows = allRows;

    if (FILTER_FIELDS && typeof FILTER_FIELDS === 'string' && FILTER_FIELDS.trim()) {
      const wanted = FILTER_FIELDS.split(',').map(s => s.trim());
      scopedRows = allRows.filter(r => wanted.includes((r['Field'] || '').toString().trim()));
    }

    const total = scopedRows.length;
    const passed = scopedRows.filter(r => r['TestResult'] === 'PASS').length;
    const failed = scopedRows.filter(r => r['TestResult'] === 'FAIL').length;
    const notExecuted = total - passed - failed;
    const passPercentage = total ? ((passed / total) * 100).toFixed(2) : '0.00';

    console.log(`\n📊 TEST EXECUTION SUMMARY (Current Run Scope)`);
    console.log(`━━━━━━━━━━━━━━━━━━━━━━━━━━━`);
    console.log(`✅ Passed:       ${passed}`);
    console.log(`❌ Failed:       ${failed}`);
    console.log(`⏳ Not Executed: ${notExecuted}`);
    console.log(`📋 Total:        ${total}`);
    console.log(`📈 Pass Rate:    ${passPercentage}%`);
    console.log(`━━━━━━━━━━━━━━━━━━━━━━━━━━━`);
    console.log(`📁 Results saved to: ${OUTPUT_EXCEL_FILE}`);
    
  } catch (error) {
    console.error(`❌ Error during cleanup: ${error.message}`);
  }
});
