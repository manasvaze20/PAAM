const xlsx = require('xlsx');

// Adjust this path if you used a FILTER_FIELDS-specific output name
const path = './output excel/Fullform/FullForm_Non_Individual_AOP_Results.xlsx';

try {
  const wb = xlsx.readFile(path);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const data = xlsx.utils.sheet_to_json(sheet);

  const landlineRows = data.filter(r => (r['Field'] || '').toString().trim() === 'Landline Number');

  console.log(`\n📊 LANDLINE NUMBER RESULTS`);
  console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
  console.log(`Total rows in results: ${data.length}`);
  console.log(`Rows for Field = "Landline Number": ${landlineRows.length}`);
  console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n');

  if (!landlineRows.length) {
    console.log('No Landline Number rows found in the results file.');
  } else {
    landlineRows.forEach((r, idx) => {
      console.log(`Row ${idx + 1} (Test_case_no: ${r['Test_case_no']})`);
      console.log(`  Scenario:      ${r['Scenario'] || ''}`);
      console.log(`  ExpectedError: ${r['Expected Error message'] || ''}`);
      console.log(`  ActualError:   ${r['ActualError'] || ''}`);
      console.log(`  TestResult:    ${r['TestResult'] || ''}`);
      console.log('');
    });
  }
} catch (err) {
  console.error('❌ Failed to read Landline results:', err.message);
}
