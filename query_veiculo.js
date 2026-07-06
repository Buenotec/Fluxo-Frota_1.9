import fetch from 'node-fetch';
import Papa from 'papaparse';

const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

// Helpers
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

async function run() {
  const veicRes = await fetch(VEIC_SHEET_URL).then(r => r.text());
  const veicDataRaw = Papa.parse(veicRes, { header: true, skipEmptyLines: true }).data;

  console.log("Analyzing vehicle records:");
  const matching = veicDataRaw.filter(row => {
    const placa = String(getVal(row, 'PLACA', 'VEICULO') || '').trim().toUpperCase();
    const frota = String(getVal(row, 'Frota', 'FROTA', 'PREFIXO') || '').trim();
    return placa === 'CZB5A23' || frota === '5525';
  });

  console.log(`Found ${matching.length} records matching CZB5A23 or 5525`);
  matching.forEach(m => console.log(m));
}

run().catch(console.error);
