# Copilot Instructions: Playwright Automation for NSDL PAN Application

## Project Overview
This is a **Playwright-based end-to-end test automation** suite for the NSDL PAN (Permanent Account Number) application registration system. Tests validate full-form submission flows for both Individual and Non-Individual (AOP/Entity) applicants using data-driven testing from Excel files.

## Architecture & Data Flow

### Test Data Model
- **Source**: Excel files in `data/` directory (XLSX format)
  - `FullForm_Individual_New_e-EKYC_TestSuite_V1.0- AUTOMATION1.xlsx` - Individual applicants
  - `FullForm_Non_Individual_AOP-(49A).xlsx` - Non-individual/AOP applicants
- **Pattern**: Each row = one test case; columns = form fields
- **Key data fields**: `Test_case_no`, `PanType`, `Category`, `Last_name`, `Mobile_Number`, `Email_ID`, `DOB`, address fields, etc.
- **Output**: Failed test cases write `ActualError` column back to Excel for tracking

### Form Structure (Hardcoded in Tests)
Target URL: `https://172.19.75.158/paam/endUserRegisterContact.html`

**Common fields** (all applicant types):
- `#type` (select) - PAN type: "New PAN - Indian Citizen (Form 49A)"
- `#cat_applicant1` (select) - Category: "ASSOCIATION OF PERSONS" for Non-Individual
- `#l_name_end` (text) - Last name
- `#date_of_birth_reg` (date) - DOB, requires Tab key press after fill
- `#email_id2` (email)
- `#rvContactNo` (phone) - Must be string to preserve leading zeros
- `#consent` (checkbox)
- `#submitForm` (button) - Submit trigger

**Non-Individual specific** (Fullform_AOP.spec.js):
- Registered office address: `#C_addr1`, `#C_town`, `#C_state`, `#C_Pincode`
- Operating address: `#O_addr1`, `#O_town`, `#O_state`, `#O_PinCode`
- Representative authority (RA) details: RA_PAN, RA_Aadhaar, RA_First_Name, RA_State, etc.

## Test Execution Patterns

### Critical Conventions
1. **CommonJS Module Format**: All tests use `const { test, expect } = require("@playwright/test")` NOT ES imports
   - Exception: `Applicant_DOB.spec.js` uses ES imports with `import` statements
2. **Excel Reading**: Use `xlsx.readFile()` and `sheet_to_json()` at module level (before test definition) to load data once
3. **Data Iteration**: Wrap assertions in `for (const row of data)` loops inside test body
4. **Mobile Numbers**: Cast with `String(row['Mobile_Number'])` to prevent Excel truncation of leading zeros
5. **Dialog Handling**: Use `page.on('dialog', async dialog => { ... capturedError = dialog.message(); ... await dialog.accept(); })`

### Example Pattern (from TGFieldTestcases.spec.js)
```javascript
const workbook = xlsx.readFile('./data/FullForm_Non_Individual_AOP-(49A).xlsx');
const data = xlsx.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);

test('Fullform Flow', async ({ page }) => {
  for (const row of data) {
    await page.goto("https://...");
    await page.selectOption('select[name="requestType"]', row['PanType']);
    await page.fill('#l_name_end', row['Last_name']);
    // After date fill, must press Tab
    await page.locator('#date_of_birth_reg').fill("08/02/1993").then(() => page.keyboard.press('Tab'));
  }
});
```

### Dialog/Error Capture Pattern (from Applicant_DOB.spec.js)
Tests capture JavaScript dialog messages (form validation errors) and write them back to Excel's `ActualError` column for analysis. Use `page.on('dialog')` before form submission.

## Page Object Model (POM)

### New Implementation
- **`pages/PANApplicationForm.js`** - Comprehensive Page Object Model for the NSDL PAN form
  - All form fields organized by section (Basic Details, Addresses, RA Details, etc.)
  - Methods for each form interaction: `fillLastName()`, `fillDateOfBirth()`, `fillRegisteredAddress()`, etc.
  - Error capture via `captureFormErrors()` - sets up dialog handler and returns promise resolving to error message
  - Hierarchical data objects for addresses and RA (Representative Authority) details

### Excel Data Management
- **`pages/ExcelTestDataManager.js`** - Handles Excel I/O and test result tracking
  - `loadTestData()` - Reads all test cases from Excel at startup
  - `buildTestDataObject(row)` - Converts Excel row to structured object matching form sections
  - `updateTestResult(rowIndex, {status, errorMessage})` - Updates in-memory test state
  - `writeResultsToExcel()` - Persists all results to output file with `TestResult` (PASS/FAIL) and `ActualError` columns
  - `getSummaryStatistics()` - Returns pass/fail counts and percentages

## Configuration & Runtime

### Playwright Config (playwright.config.js)
```javascript
testDir: './tests'           // Runs all .spec.js files
timeout: 40 seconds          // Per test timeout
baseURL: 'https://172.19.75.158/paam/...'
browsers: chromium           // Only Chromium configured
reporters: 'html'            // HTML report in playwright-report/
trace: 'on'                  // Full trace recording
screenshots: 'on'            // On failure
video: 'on'                  // Full video capture
ignoreHTTPSErrors: true      // Self-signed cert bypass
```

### Running Tests
```bash
npx playwright test                    # Run all tests
npx playwright test tests/Fullform_AOP_POM.spec.js  # Run comprehensive Non-Individual test with POM
npx playwright test tests/TGFieldTestcases_POM.spec.js  # Run basic form test with POM
npx playwright show-report             # View HTML report with results
```

### Test Result Output
- Excel output file: `FullForm_Non_Individual_Results.xlsx` or `FullForm_Non_Individual_AOP_Results.xlsx`
- Columns: `TestResult` (PASS/FAIL), `ActualError` (error message if failed), `ExecutedAt` (timestamp)
- Console summary shows: passed count, failed count, total count, pass percentage

## Common Issues & Gotchas

1. **Unused Variables**: Linter flags variables declared but not used (e.g., `O_Zip_Code` in Fullform_AOP.spec.js line 44)—safe to remove
2. **Excel Spacing**: File names have inconsistent spacing (`FullForm_Individual_New_e-EKYC_TestSuite_V1.0- AUTOMATION1.xlsx`)—use exact paths in tests
3. **Date Field Tab Press**: Required after filling `#date_of_birth_reg`—omitting causes validation issues
4. **Mixed Module Systems**: Some tests use CommonJS (`require`), others ES modules (`import`)—maintain consistency per file
5. **Permission Dialogs**: Use `.catch(() => {})` or `isVisible()` check before clicking "Allow all" button (browser/device dependent)

## Key Files Reference
- `tests/TGFieldTestcases_POM.spec.js` - **NEW** Basic form flow with POM and Excel results
- `tests/Fullform_AOP_POM.spec.js` - **NEW** Complete Non-Individual flow with full address/RA details and error capture
- `pages/PANApplicationForm.js` - **NEW** Page Object Model with all form interactions
- `pages/ExcelTestDataManager.js` - **NEW** Excel I/O and test result tracking
- `tests/TGFieldTestcases.spec.js` - Original basic test (legacy)
- `tests/Fullform_AOP.spec.js` - Original complex test (legacy)
- `tests/Applicant_DOB.spec.js` - Error capture pattern reference (ES modules)
- `pages/TokenGeneration.js` - Incomplete page object (deprecated)
