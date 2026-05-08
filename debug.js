const XLSX = require('xlsx');
const wb = XLSX.readFile('users.xlsx');
const ws = wb.Sheets[wb.SheetNames[0]];
const rows = XLSX.utils.sheet_to_json(ws);
console.log('Colonnes :', Object.keys(rows[0]));
console.log('Ligne 1 :', rows[0]);