const xlsx = require('xlsx');

const wb = xlsx.readFile('./testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx');
const ws = wb.Sheets[wb.SheetNames[0]];
const data = xlsx.utils.sheet_to_json(ws);

console.log('\n📊 SAMPLE TEST CASES');
console.log('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━');

for (let i = 0; i < Math.min(5, data.length); i++) {
  const r = data[i];
  console.log(`\nRow ${i+1}:`);
  console.log(`  Test Case: ${r['Test_case_no']}`);
  console.log(`  Field Being Tested: ${r['Field']}`);
  console.log(`  Scenario: ${r['Scenario']}`);
  console.log(`  RA_Area/STD Code: ${r['Area / STD Code(RA)']}`);
  console.log(`  Expected Error: ${r['Expected Error message']}`);
}
