const xlsx = require('xlsx');
const path = './output excel/Fullform/FullForm_Non_Individual_Results.xlsx';
try {
  const wb = xlsx.readFile(path);
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const data = xlsx.utils.sheet_to_json(sheet);
  console.log(`\n✅ Loaded ${data.length} rows from ${path}\n`);
  const n = Math.min(5, data.length);
  for (let i=0;i<n;i++) {
    console.log(`--- Result Row ${i+1} ---`);
    console.log(JSON.stringify(data[i], null, 2));
    console.log('');
  }
} catch (err) {
  console.error('❌ Failed to read results:', err.message);
}
