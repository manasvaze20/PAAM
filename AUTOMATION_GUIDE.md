# NSDL PAN Automation - Quick Reference Guide

## 🚀 Quick Start

### Run Tests with POM and Excel Results
```bash
# Basic form test (faster, minimal checks)
npx playwright test tests/TGFieldTestcases_POM.spec.js

# Full form test (complete flow with all fields)
npx playwright test tests/Fullform_AOP_POM.spec.js

# Run all tests
npx playwright test

# View results
npx playwright show-report
```

## 📊 Test Results

After each test run, results are automatically written to Excel:
- **Basic test output**: `data/FullForm_Non_Individual_Results.xlsx`
- **Full test output**: `data/FullForm_Non_Individual_AOP_Results.xlsx`

Each row in the output file contains:
- `TestResult`: **PASS** or **FAIL**
- `ActualError`: Error message from form validation (if failed)
- `ExecutedAt`: ISO timestamp of execution

## 📄 Page Object Model (PANApplicationForm)

### Initialization
```javascript
const form = new PANApplicationForm(page);
```

### Basic Details
```javascript
await form.navigateToForm();                    // Go to form URL
await form.handlePermissionDialog();            // Click "Allow all" if shown
await form.selectPANType('panType');           // Select from dropdown
await form.selectCategory('category');         // Select category
await form.fillLastName('lastName');           // Fill text field
await form.fillDateOfBirth('DD/MM/YYYY');      // Fill date (auto-tabs)
await form.fillEmail('email@example.com');     // Fill email
await form.fillMobileNumber('9876543210');     // Fill phone (as string)
await form.checkConsent();                     // Check consent box
```

### Addresses
```javascript
// Registered Office Address
await form.fillRegisteredAddress({
  addr1: 'Flat/Room/Door No',
  addr2: 'Building Name',
  addr3: 'Road/Street',
  addr4: 'Area/Locality',
  town: 'City',
  country: 'INDIA',
  state: 'MAHARASHTRA',
  pincode: '400001'
});

// OFFICE Address
await form.fillOperatingAddress({
  addr1: 'Flat/Room/Door No',
  // ... same structure
});
```

### Telephone & Contact
```javascript
await form.fillTelephoneDetails({
  countryCode: '+91',
  areaSTDCode: '022',
  landline: '1234567890',
  email: 'contact@example.com'
});
```

### Representative Authority (RA)
```javascript
await form.fillRepresentativeAuthority({
  pan: 'AAAPA5055K',
  aadhaar: '123456789012',
  firstName: 'John',
  middleName: 'Kumar',
  lastName: 'Doe',
  address: {
    addr1: 'Flat 1',
    addr2: 'Building A',
    addr3: 'Street Name',
    addr4: 'Area',
    town: 'Mumbai',
    country: 'INDIA',
    state: 'MAHARASHTRA',
    pincode: '400001'
  },
  telephone: {
    countryCode: '+91',
    areaSTDCode: '022',
    landline: '1234567890',
    mobile: '9876543210',
    email: 'ra@example.com'
  }
});
```

### Error Capture & Submission
```javascript
// Capture validation errors
const errorPromise = form.captureFormErrors();
await form.submitForm();
const error = await errorPromise;

if (error) {
  console.log('Form validation error:', error);
}
```

## 📋 Excel Data Manager

### Loading Data
```javascript
const dataManager = new ExcelTestDataManager('./data/input.xlsx', './data/output.xlsx');
const testData = dataManager.loadTestData();  // Load all rows
```

### Accessing Test Cases
```javascript
const allData = dataManager.getAllTestData();
const singleCase = dataManager.getTestCase(0);  // Index 0

// Build structured data object
const testObj = dataManager.buildTestDataObject(row);
// Returns: { testCaseNo, panType, category, lastName, email, regAddress, opAddress, ra, ... }
```

### Recording Results
```javascript
// Update result for a test case
dataManager.updateTestResult(0, {
  status: 'PASS',  // or 'FAIL'
  errorMessage: ''  // or error text
});

// Write all results back to Excel
dataManager.writeResultsToExcel();

// Get statistics
const stats = dataManager.getSummaryStatistics();
// Returns: { total, passed, failed, notExecuted, passPercentage }
```

## 🔍 Excel File Structure

### Input Columns (from FullForm_Non_Individual_AOP-(49A).xlsx)
```
Test_case_no | PanType | Category | Last_name | DOB | Email_ID | Mobile_Number |
C_addr1 | C_addr2 | C_town | C_state | C_PinCode |
O_addr1 | O_addr2 | O_town | O_state | O_PinCode |
RA_PAN | RA_Aadhaar | RA_First_Name | RA_State | ...
```

### Output Columns (added by ExcelTestDataManager)
```
[All input columns above] | TestResult | ActualError | ExecutedAt
```

## ⚠️ Common Pitfalls

| Issue | Solution |
|-------|----------|
| Mobile number loses leading zeros | Cast with `String()` before filling |
| Date field validation fails | Always press Tab after filling DOB |
| "Allow all" button not found | Use `isVisible()` check or `.catch()` |
| Dialog error not captured | Set up error handler BEFORE submit |
| Excel file open in Excel | Close Excel before running tests (file is locked) |
| Tests timeout on selects | Add `await page.waitForTimeout(3000)` after dropdowns |

## 📁 File Organization

```
├── pages/
│   ├── PANApplicationForm.js           # Page Object Model
│   └── ExcelTestDataManager.js         # Excel utilities
├── tests/
│   ├── TGFieldTestcases_POM.spec.js    # Basic flow (fastest)
│   └── Fullform_AOP_POM.spec.js        # Complete flow (thorough)
├── data/
│   ├── FullForm_Non_Individual_AOP-(49A).xlsx     # Input test data
│   ├── FullForm_Non_Individual_Results.xlsx       # Basic test output
│   └── FullForm_Non_Individual_AOP_Results.xlsx   # Full test output
└── .github/
    └── copilot-instructions.md         # AI agent guidelines
```

## 🐛 Debugging Tips

### Enable verbose logging
```javascript
// In test file
console.log(`TC${index + 1}: Starting test...`);
console.log(`  PAN Type: ${testData.panType}`);
console.log(`  Category: ${testData.category}`);
```

### Check form field values
```javascript
const value = await page.inputValue('#l_name_end');
console.log('Last name value:', value);
```

### Wait for dynamic content
```javascript
await page.waitForSelector('#dynamic-element', { timeout: 5000 });
```

### Take screenshot on failure
```javascript
catch (error) {
  await page.screenshot({ path: `failure-${Date.now()}.png` });
  throw error;
}
```

## 📞 Support

For issues or updates to the automation framework:
1. Check existing test files in `tests/` for pattern examples
2. Review error messages in test output Excel file
3. Examine Playwright report in `playwright-report/index.html`
4. Check trace recordings for detailed interaction logs
