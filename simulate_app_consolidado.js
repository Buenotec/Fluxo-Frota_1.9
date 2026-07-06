import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMBUSTIVEL_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Combustivel';
const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

// Helper functions exactly as in App.tsx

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

const parseNumeric = (val, isKm = false) => {
  return parseNumberBR(val, isKm);
};

const parseDataAuto = (dateStr) => {
  if (!dateStr) return null;
  const s = String(dateStr).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const parts = s.split('-');
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  return new Date(s);
};

const formatDateISO = (date) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
};

const getMesRef = (date) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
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

const normalizeOperacao = (op) => {
  if (!op) return 'N/A';
  return String(op).trim().toUpperCase();
};

const normalizeFrota = (fr) => {
  if (!fr) return '';
  return String(fr).trim().toUpperCase();
};

async function run() {
  const [kmRes, combRes, veicRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(COMBUSTIVEL_SHEET_URL).then(r => r.text()),
    fetch(VEIC_SHEET_URL).then(r => r.text()),
  ]);

  const kmRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;
  const combRaw = Papa.parse(combRes, { header: true, skipEmptyLines: true }).data;
  const veicRaw = Papa.parse(veicRes, { header: true, skipEmptyLines: true }).data;

  // Simulate parsing and filtering KM records for May 2026:
  const processedKm = kmRaw.map((row, idx) => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = formatDateISO(dateObj);
    const anoMes = getMesRef(dateObj);
    
    const kmIniRaw = getVal(row, 'KM_INICIAL', 'KM INICIAL');
    const kmFinRaw = getVal(row, 'KM_FINAL', 'KM FINAL');
    const kmProdRaw = getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO');
    const kmTotalRaw = getVal(row, 'KM_TOTAL', 'KM TOTAL');

    const kmIni = parseNumeric(kmIniRaw, true);
    const kmFin = parseNumeric(kmFinRaw, true);
    const kmProd = (kmProdRaw !== undefined && kmProdRaw !== null && String(kmProdRaw).trim() !== "") ? parseNumeric(kmProdRaw, true) : -1;
    const kmTotal = (kmTotalRaw !== undefined && kmTotalRaw !== null && String(kmTotalRaw).trim() !== "") ? parseNumeric(kmTotalRaw, true) : (kmFin > kmIni && kmIni > 0 ? kmFin - kmIni : 0);

    const operacao = normalizeOperacao(getVal(row, 'OPERACAO', 'OPERAÇÃO'));
    const frota = normalizeFrota(getVal(row, 'FROTA', 'Frota')) || 'N/A';

    return {
      PLACA: String(getVal(row, 'PLACA') || '').trim(),
      DATA: dateStr,
      anoMes: anoMes,
      KM_INICIAL: kmIni,
      KM_FINAL: kmFin,
      KM_TOTAL: kmTotal,
      KM_PRODUTIVO: kmProd,
      OPERACAO: operacao,
      FROTA: frota,
      isKMRecord: true
    };
  }).filter(r => r.anoMes === '2026-05'); // Let's check for May 2026

  // Now let's calculate the aggregations exactly as in consolidatedReportData
  const byId = new Map();
  processedKm.forEach(row => {
    const id = row.PLACA || 'SEM PLACA';
    const existing = byId.get(id) || {
      id,
      placa: id,
      frota: row.FROTA,
      operacao: row.OPERACAO,
      kmInicial: 999999999,
      kmFinal: 0,
      km: 0,
      kmTotal: 0,
      kmProdutivo: 0,
      kmProdutivoSum: 0,
      maxKmProdutivo: 0,
      litros: 0,
      valor: 0,
      recordCount: 0
    };

    const tripKm = row.KM_TOTAL > 0 ? row.KM_TOTAL : ((row.KM_FINAL > row.KM_INICIAL && row.KM_INICIAL > 0) ? (row.KM_FINAL - row.KM_INICIAL) : 0);
    existing.kmTotal += tripKm;
    
    const prod = km_prod_calc(row);
    if (prod > (existing.maxKmProdutivo || 0)) existing.maxKmProdutivo = prod;
    existing.kmProdutivoSum += prod;
    
    existing.recordCount++;
    
    if (row.KM_INICIAL > 0 && row.KM_INICIAL < existing.kmInicial) existing.kmInicial = row.KM_INICIAL;
    if (row.KM_FINAL > existing.kmFinal) existing.kmFinal = row.KM_FINAL;
    
    byId.set(id, existing);
  });

  // Finalize totals
  const targets = ['CZB5A23', 'CZB5A21', 'CZB5A49'];
  targets.forEach(target => {
    const v = byId.get(target);
    if (!v) {
      console.log(`Vehicle ${target} not found in consolidated report maps!`);
      return;
    }
    const rangeKm = (v.kmFinal > v.kmInicial && v.kmInicial > 0) ? (v.kmFinal - v.kmInicial) : 0;
    const finalKmTotal = v.kmTotal > 0 ? v.kmTotal : rangeKm;
    v.kmTotal = Math.round(finalKmTotal * 100) / 100;

    const finalKmProd = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : finalKmTotal;
    v.kmProdutivo = Math.round(finalKmProd * 100) / 100;
    
    console.log(`\nVEHICLE: ${target} (Frota ${v.frota})`);
    console.log(`  kmInicial = ${v.kmInicial}`);
    console.log(`  kmFinal = ${v.kmFinal}`);
    console.log(`  v.kmTotal = ${v.kmTotal}`);
    console.log(`  v.kmProdutivoSum = ${v.kmProdutivoSum}`);
    console.log(`  v.kmProdutivo = ${v.kmProdutivo}`);
  });
}

run().catch(e => console.error(e));
