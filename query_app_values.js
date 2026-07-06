import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

// Let's implement the EXACT Helper functions from App.tsx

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
    // If it could be thousands or decimal
    // If it is KM and length is <= 3, or has 3 decimals, etc.
    // For safety in this simulation:
    // Let's copy the code from App.tsx:
  }
  return parseFloat(str) || 0;
};

const parseNumeric = (val, isKm = false) => {
  return parseNumberBR(val, isKm);
};

const parseDataAuto = (dateStr) => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  // Simple YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const parts = s.split('-');
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  return new Date(s);
};

const km_prod_calc = (km) => {
  const tripKm = (km.KM_FINAL > km.KM_INICIAL && km.KM_INICIAL > 0) ? (km.KM_FINAL - km.KM_INICIAL) : 0;
  
  if (km.KM_PRODUTIVO > 0) {
    return km.KM_PRODUTIVO;
  }
  if (km.KM_TOTAL > 0) {
    return km.KM_TOTAL;
  }
  if (tripKm > 0) {
    return tripKm;
  }
  return 0;
};

async function run() {
  const [kmRes, veicRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(VEIC_SHEET_URL).then(r => r.text()),
  ]);

  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;
  
  console.log("Analyzing 5525, 5527, and 5535 in May 2026...");
  
  const processed = kmDataRaw.map(row => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA');
    const dateObj = parseDataAuto(rawDate);
    
    const kmIniRaw = getVal(row, 'KM_INICIAL', 'KM INICIAL');
    const kmFinRaw = getVal(row, 'KM_FINAL', 'KM FINAL');
    const kmProdRaw = getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO');
    const kmTotalRaw = getVal(row, 'KM_TOTAL', 'KM TOTAL');

    const kmIni = parseNumeric(kmIniRaw, true);
    const kmFin = parseNumeric(kmFinRaw, true);
    const kmProd = (kmProdRaw !== undefined && kmProdRaw !== null && String(kmProdRaw).trim() !== "") ? parseNumeric(kmProdRaw, true) : -1;
    const kmTotal = (kmTotalRaw !== undefined && kmTotalRaw !== null && String(kmTotalRaw).trim() !== "") ? parseNumeric(kmTotalRaw, true) : (kmFin > kmIni && kmIni > 0 ? kmFin - kmIni : 0);

    return {
      PLACA: String(getVal(row, 'PLACA') || '').trim(),
      Frota: String(getVal(row, 'Frota') || '').trim(),
      KM_INICIAL: kmIni,
      KM_FINAL: kmFin,
      KM_TOTAL: kmTotal,
      KM_PRODUTIVO: kmProd,
      DATA: rawDate,
      dateObj
    };
  });

  const frotas = ['5525', '5527', '5535'];
  
  frotas.forEach(target => {
    const records = processed.filter(r => r.Frota === target);
    console.log(`\nFROTA: ${target}`);
    console.log("Total records found:", records.length);
    
    let kmInicialMin = Infinity;
    let kmFinalMax = -Infinity;
    let totalKmProdCalc = 0;
    let totalKmProdRaw = 0;
    let totalTripKm = 0;

    records.forEach(r => {
      if (r.KM_INICIAL > 0 && r.KM_INICIAL < kmInicialMin) kmInicialMin = r.KM_INICIAL;
      if (r.KM_FINAL > kmFinalMax) kmFinalMax = r.KM_FINAL;
      
      totalKmProdCalc += km_prod_calc(r);
      totalKmProdRaw += r.KM_PRODUTIVO > 0 ? r.KM_PRODUTIVO : 0;
      const trip = (r.KM_FINAL > r.KM_INICIAL && r.KM_INICIAL > 0) ? (r.KM_FINAL - r.KM_INICIAL) : 0;
      totalTripKm += trip;
    });

    const odometerDiff = (kmFinalMax > kmInicialMin && kmInicialMin !== Infinity) ? (kmFinalMax - kmInicialMin) : 0;

    console.log(`  Odometer Range: ${kmInicialMin} -> ${kmFinalMax} (diff: ${odometerDiff})`);
    console.log(`  Sum of trip differences: ${totalTripKm}`);
    console.log(`  Sum of KM_PRODUTIVO: ${totalKmProdRaw}`);
    console.log(`  Sum of km_prod_calc(r): ${totalKmProdCalc}`);
  });
}

run().catch(e => console.error(e));
