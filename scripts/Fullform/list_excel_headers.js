const xlsx = require('xlsx');
const path = './testdata/Fullform/New Non-individual (Form 94)/FullForm_Non_Individual_AOP-(49A).xlsx';
const wb = xlsx.readFile(path);
const ws = wb.Sheets[wb.SheetNames[0]];
const data = xlsx.utils.sheet_to_json(ws);
if (!data || data.length === 0) {
  console.error('No rows found');
  process.exit(1);
}
console.log('Columns:');
console.log(Object.keys(data[0]).join('|'));
console.log('\nSample row keys & values:');
const sample = data[0];
Object.entries(sample).slice(0,50).forEach(([k,v]) => console.log(`${k} => ${String(v).slice(0,80)}`));
console.log('\nTotal rows:', data.length);