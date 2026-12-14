const ExcelTestDataManager = require('../../pages/Fullform/ExcelTestDataManager');

const INPUT_EXCEL_FILE = './testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx';

(async () => {
  try {
    const mgr = new ExcelTestDataManager(INPUT_EXCEL_FILE, './output excel/Fullform/dry_run_output.xlsx');
    const data = mgr.loadTestData();
    console.log(`\n✅ Loaded ${data.length} rows from ${INPUT_EXCEL_FILE}\n`);

    const sampleCount = Math.min(5, data.length);
    for (let i = 0; i < sampleCount; i++) {
      console.log(`--- Row ${i + 1} (raw Excel row) ---`);
      console.log(JSON.stringify(data[i], null, 2));
      console.log('');

      // Show transformed object
      const obj = mgr.buildTestDataObject(data[i]);
      console.log(`--- Row ${i + 1} (transformed object) ---`);
      console.log(JSON.stringify(obj, null, 2));
      console.log('\n');
    }

    console.log('✅ Dry-run complete.');
    process.exit(0);
  } catch (err) {
    console.error('❌ Dry-run failed:', err);
    process.exit(2);
  }
})();
