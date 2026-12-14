const xlsx = require('xlsx');

const wb = xlsx.readFile('./testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx');
const ws = wb.Sheets[wb.SheetNames[0]];
const data = xlsx.utils.sheet_to_json(ws);

const withExpectedErrors = data.filter(r => r['Expected Error message'] && r['Expected Error message'].trim());

console.log('\n📊 EXPECTED ERRORS IN TEST DATA');
console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');
console.log(`Total test cases: ${data.length}`);
console.log(`Tests with Expected Error message: ${withExpectedErrors.length}`);
console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');

if (withExpectedErrors.length > 0) {
  console.log('\n📋 Sample test cases with expected errors:');
  withExpectedErrors.slice(0, 15).forEach((r, i) => {
    const rowNum = data.indexOf(r) + 1;
    console.log(`  Row ${rowNum}: TC ${r['Test_case_no']} - Field: ${r['Field']} - Expected: ${r['Expected Error message']}`);
  });
  console.log(`  ... and ${withExpectedErrors.length - 15} more`);
}
