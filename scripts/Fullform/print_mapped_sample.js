const path = require('path');
const ExcelTestDataManager = require('../../pages/Fullform/ExcelTestDataManager');

// Build absolute paths so the script can be run from project root
const INPUT_EXCEL_FILE = path.join(__dirname, '..', '..', 'testdata', 'Fullform', 'New Non-individual (Form 94)', 'FullForm_Non_Individual_AOP-(49A).xlsx');
const OUTPUT_EXCEL_FILE = path.join(__dirname, '..', '..', 'output excel', 'Fullform', 'FullForm_Non_Individual_AOP_Results_sample.xlsx');

(function main() {
  try {
    const manager = new ExcelTestDataManager(INPUT_EXCEL_FILE, OUTPUT_EXCEL_FILE);
    const allRows = manager.loadTestData();

    if (!allRows || allRows.length === 0) {
      console.log('No test data rows found in Excel.');
      return;
    }

    // Allow overriding the row index via env var ROW_INDEX (0-based)
    const idxFromEnv = process.env.ROW_INDEX ? Number(process.env.ROW_INDEX) : 0;
    const safeIndex = Number.isFinite(idxFromEnv) ? idxFromEnv : 0;
    const rowIndex = Math.min(Math.max(safeIndex, 0), allRows.length - 1);

    const row = allRows[rowIndex];
    const mapped = manager.buildTestDataObject(row);

    console.log('============================================================');
    console.log(`Sample Excel row index : ${rowIndex}`);
    console.log(`Test_case_no           : ${row['Test_case_no']}`);
    console.log(`Field                  : ${row['Field']}`);
    console.log('============================================================');

    const rawKeys = [
      'RA_Area / STD Code',
      'Communication Area',
      'Communication Building',
      'Communication City',
      'Communication Flat',
      'Communication PIN Code',
      'Communication Road',
      'Communication Zip Code',
      'Landline Number',
      'RA Area',
      'RA City',
      'RA PIN Code',
      'RA Landline Number',
      'Representative Assessee- Last Name',
      'Representative Assessee Flat',
      'Representative Assessee Building',
      'Representative Assessee Road'
    ];

    console.log('\n>>> Raw Excel columns (subset)');
    rawKeys.forEach(key => {
      if (key in row) {
        console.log(`${key}:`, row[key]);
      } else {
        console.log(`${key}: <column not present in this row>`);
      }
    });

    console.log('\n>>> Mapped testDataObject fields');
    console.dir({
      testCaseNo: mapped.testCaseNo,
      regAddress: mapped.regAddress,
      telephone: mapped.telephone,
      raLastName: mapped.ra.lastName,
      raAddress: mapped.ra.address,
      raTelephone: mapped.ra.telephone
    }, { depth: null });

    console.log('\nUse ROW_INDEX=<n> node scripts/print_mapped_sample.js to inspect another row.');
  } catch (error) {
    console.error('Error while printing mapped sample row:', error && error.message ? error.message : error);
  }
})();
