const Papa = require('papaparse');

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';

const parseNumberBR = (val, isKm = false) => {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return val;
  let str = String(val).trim().replace(/R\$/g, '').replace(/\s/g, '');
  if (!str) return 0;
  if (str.includes(',') && str.includes('.')) {
    str = str.replace(/\./g, '').replace(',', '.');
  } else if (str.includes(',')) {
    str = str.replace(',', '.');
  } else if (str.includes('.')) {
    const parts = str.split('.');
    if (parts.length === 2 && parts[1].length === 3 && isKm) {
      str = str.replace('.', '');
    }
  }
  const num = parseFloat(str.replace(/[^\d.-]/g, ''));
  return isNaN(num) ? 0 : num;
};

const getVal = (row, ...keys) => {
  const rowKeys = Object.keys(row);
  for (const tk of keys) {
    const foundKey = rowKeys.find(rk => rk.trim().toUpperCase() === tk.toUpperCase());
    if (foundKey) {
      return row[foundKey];
    }
  }
  return undefined;
};

async function test() {
  const res = await fetch(KM_SHEET_URL).then(r => r.text());
  const data = Papa.parse(res, { header: true, skipEmptyLines: true }).data;
  
  // Filter for those three vehicles
  // Placas: CZB5A23 (5525), CZB5A21 (5527), CZB5A49 (5535)
  // Let's check for "maio 2026" or all dates?
  // Let's filter by the target month. The user's comparison starts around May 2026. Let's see.
  const targets = ['CZB5A23', 'CZB5A21', 'CZB5A49', '5525', '5527', '5535'];
  
  const filtered = data.filter(r => {
    const pl = String(getVal(r, 'PLACA') || '').trim().toUpperCase();
    const fr = String(getVal(r, 'FROTA') || '').trim().toUpperCase();
    return targets.includes(pl) || targets.includes(fr);
  });
  
  console.log(`Found ${filtered.length} total rows for those vehicles.`);
  
  // Group by vehicle
  const groups = {};
  filtered.forEach(r => {
    let pl = String(getVal(r, 'PLACA') || '').trim().toUpperCase();
    if (!pl) pl = String(getVal(r, 'FROTA') || '').trim().toUpperCase();
    
    if (!groups[pl]) groups[pl] = [];
    groups[pl].push(r);
  });
  
  Object.keys(groups).forEach(pl => {
    console.log(`\nVEHICLE: ${pl}`);
    let sumProd = 0;
    let sumDiff = 0;
    let minIni = Infinity;
    let maxFin = -Infinity;
    
    groups[pl].forEach((r, idx) => {
      const dataStr = getVal(r, 'DATA');
      const ini = parseNumberBR(getVal(r, 'KM_INICIAL'), true);
      const fin = parseNumberBR(getVal(r, 'KM_FINAL'), true);
      const prod = parseNumberBR(getVal(r, 'KM_PRODUTIVO'), true);
      const diff = fin - ini;
      
      sumProd += prod;
      sumDiff += diff;
      if (ini > 0 && ini < minIni) minIni = ini;
      if (fin > maxFin) maxFin = fin;
      
      console.log(`  Row ${idx+1}: Date=${dataStr} Ini=${ini} Fin=${fin} Diff=${diff} Prod=${prod}`);
    });
    
    const range = (maxFin > minIni && minIni !== Infinity) ? (maxFin - minIni) : 0;
    console.log(`  SUMMARY:`);
    console.log(`    Sum of KM_PRODUTIVO = ${sumProd}`);
    console.log(`    Sum of KM Differences = ${sumDiff}`);
    console.log(`    Min Ini = ${minIni}, Max Fin = ${maxFin}, Range = ${range}`);
  });
}

test();
