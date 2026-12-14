const xlsx = require('xlsx');

const wb = xlsx.readFile('./output excel/Fullform/FullForm_Non_Individual_Results.xlsx');
const ws = wb.Sheets[wb.SheetNames[0]];
const data = xlsx.utils.sheet_to_json(ws);

const withErrors = data.filter(r => r.ActualError && r.ActualError.trim());
const withDialogErrors = data.filter(r => r.ActualError && r.ActualError.includes('Dialog:'));
const withInlineErrors = data.filter(r => r.ActualError && r.ActualError.includes('Inline:'));

console.log('\n📊 ERROR CAPTURE REPORT');
console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━');
console.log(`Total test cases: ${data.length}`);
console.log(`Tests with ActualError: ${withErrors.length}`);
console.log(`  - Dialog errors: ${withDialogErrors.length}`);
console.log(`  - Inline errors: ${withInlineErrors.length}`);
console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━');

if (withErrors.length > 0) {
  console.log('\n📋 Sample error messages:');
  withErrors.slice(0, 10).forEach((r, i) => {
    const rowNum = data.indexOf(r) + 1;
    const errMsg = r.ActualError.substring(0, 80);
    console.log(`  Row ${rowNum}: ${r.TestResult} - ${errMsg}`);
  });
}
