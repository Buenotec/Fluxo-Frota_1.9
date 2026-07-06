import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';

// Helper functions copied from App.tsx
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
  
  let str = String(val).trim()
    .replace(/R\$/g, '')
    .replace(/\s/g, '');
  
  if (!str) return 0;

  if (str.includes(',') && str.includes('.')) {
    str = str.replace(/\./g, '').replace(',', '.');
  } else if (str.includes(',')) {
    str = str.replace(',', '.');
  } else if (str.includes('.')) {
    // Determine if it is a thousand separator or a decimal point
    const parts = str.split('.');
    if (parts.length > 2) {
      str = str.replace(/\./g, '');
    } else if (parts[1].length === 3 && isKm) {
      str = str.replace(/\./g, '');
    } else {
      // Treat as decimal
    }
  }
  return parseFloat(str) || 0;
};

// Precise date parser from App.tsx (let's check App.tsx's parseDataAuto)
const parseDataAuto = (dateStr) => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const parts = s.split('-');
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  if (/^\d{2}\/\d{2}\/\d{4}/.test(s)) {
    const parts = s.split('/');
    return new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
  }
  return new Date(s);
};

const getMesRef = (date) => {
  if (!date || isNaN(date.getTime())) return '';
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  return mm;
};

async function run() {
  const kmRes = await fetch(KM_SHEET_URL).then(r => r.text());
  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;
  
  console.log("Analyzing 5525 RAW entries for date parsing:");
  
  const processed = kmDataRaw.map((row, index) => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = dateObj ? dateObj.toISOString().split('T')[0] : 'INVALID';
    const month = getMesRef(dateObj);
    
    const kmIni = parseNumberBR(getVal(row, 'KM_INICIAL', 'KM INICIAL'), true);
    const kmFin = parseNumberBR(getVal(row, 'KM_FINAL', 'KM FINAL'), true);
    const kmProd = parseNumberBR(getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO'), true);
    
    return {
      index,
      rawDate,
      dateStr,
      month,
      Frota: String(getVal(row, 'Frota', 'FROTA') || '').trim(),
      Placa: String(getVal(row, 'Placa', 'PLACA') || '').trim(),
      KM_INICIAL: kmIni,
      KM_FINAL: kmFin,
      KM_PRODUTIVO: kmProd
    };
  });
  
  const records5525 = processed.filter(r => r.Frota === '5525' || r.Placa === 'CZB5A23');
  console.log("Records Count for 5525:", records5525.length);
  records5525.forEach(r => {
    console.log(`Index: ${r.index} | RawDate: "${r.rawDate}" -> Converted: "${r.dateStr}" (Month: "${r.month}") | KP: ${r.KM_PRODUTIVO} | KM: ${r.KM_INICIAL} -> ${r.KM_FINAL}`);
  });
}

run().catch(console.error);
