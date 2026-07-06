import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';

const normalizeKey = (k) => String(k).toUpperCase().replace(/[^A-Z0-9]/g, '');

const getVal = (row, ...keys) => {
  if (!row) return undefined;
  for (const key of keys) {
    if (row[key] !== undefined) return row[key];
  }
  const rowKeys = Object.keys(row);
  for (const key of keys) {
    const normKey = normalizeKey(key);
    for (let i = 0; i < rowKeys.length; i++) {
      const rk = rowKeys[i];
      if (normalizeKey(rk) === normKey) return row[rk];
    }
  }
  return undefined;
};

const parseNumberBR = (val, isKm = false) => {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return val;
  return parseFloat(String(val).replace(/\./g, '').replace(',', '.')) || 0;
};

async function run() {
  const kmRes = await fetch(KM_SHEET_URL).then(r => r.text());
  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;

  const rows5535 = kmDataRaw.filter(row => String(row.Frota || row.FROTA || '').trim() === '5535');
  
  let calculatedSum = 0;
  rows5535.forEach((row, idx) => {
    const kmIni = parseNumberBR(getVal(row, 'KM_INICIAL', 'KM INICIAL'));
    const kmFin = parseNumberBR(getVal(row, 'KM_FINAL', 'KM FINAL'));
    const kmProd = parseNumberBR(getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO'));
    const trip = (kmFin > kmIni && kmIni > 0) ? (kmFin - kmIni) : 0;
    
    calculatedSum += kmProd;
    console.log(`Row ${idx+1}: Date=${row.Data} KM_INICIAL=${kmIni} KM_FINAL=${kmFin} KM_PRODUTIVO=${kmProd} trip=${trip}`);
  });
  console.log("TSX raw calculated sum of KM PRODUTIVO:", calculatedSum);
}

run().catch(e => console.error(e));
