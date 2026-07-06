import ts from 'typescript';
import fs from 'fs';
import path from 'path';

// Let's read App.tsx and see if we can find if there's any file we can parse or if we can run a node simulation of the App's useMemos.
// Actually, we can write a clean script that fetches the Google Sheets data, uses the exact formulas from App.tsx, and prints the result.

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';
const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

// Simple csv parser that handles quotes and commas
function parseCSV(csvText: string): any[] {
  const lines: string[] = [];
  let currentLine: string[] = [];
  let currentToken = '';
  let inQuotes = false;
  
  for (let i = 0; i < csvText.length; i++) {
    const c = csvText[i];
    const next = csvText[i + 1];
    
    if (c === '"') {
      if (inQuotes && next === '"') {
        currentToken += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (c === ',' && !inQuotes) {
      currentLine.push(currentToken);
      currentToken = '';
    } else if ((c === '\r' || c === '\n') && !inQuotes) {
      if (c === '\r' && next === '\n') {
        i++;
      }
      currentLine.push(currentToken);
      lines.push(JSON.stringify(currentLine));
      currentLine = [];
      currentToken = '';
    } else {
      currentToken += c;
    }
  }
  if (currentToken || currentLine.length > 0) {
    currentLine.push(currentToken);
    lines.push(JSON.stringify(currentLine));
  }
  
  if (lines.length < 2) return [];
  const parsedHeaders = JSON.parse(lines[0]);
  const results: any[] = [];
  for (let l = 1; l < lines.length; l++) {
    const cells = JSON.parse(lines[l]);
    if (cells.length === 1 && cells[0] === '') continue;
    const obj: any = {};
    parsedHeaders.forEach((h: string, idx: number) => {
      obj[h.trim()] = cells[idx] !== undefined ? cells[idx].trim() : '';
    });
    results.push(obj);
  }
  return results;
}

const getVal = (row: any, ...keys: string[]): any => {
  const rowKeys = Object.keys(row);
  for (const tk of keys) {
    const foundKey = rowKeys.find(rk => rk.trim().toUpperCase() === tk.toUpperCase().replace(/_/g, ' '));
    if (foundKey) return row[foundKey];
    const foundKey2 = rowKeys.find(rk => rk.trim().toUpperCase() === tk.toUpperCase().replace(/\s/g, '_'));
    if (foundKey2) return row[foundKey2];
    const foundKey3 = rowKeys.find(rk => rk.trim().toUpperCase() === tk.toUpperCase());
    if (foundKey3) return row[foundKey3];
  }
  return undefined;
};

const parseNumberBR = (val: any, isKm: boolean = false): number => {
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

const parseNumeric = (val: any, isKm: boolean = false): number => {
  return parseNumberBR(val, isKm);
};

const parseDataAuto = (dateStr: any): Date | null => {
  if (!dateStr) return null;
  if (dateStr instanceof Date) return isNaN(dateStr.getTime()) ? null : dateStr;
  const s = String(dateStr).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const parts = s.split('-');
    return new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  }
  // format dd/mm/yyyy
  if (/^\d{2}\/\d{2}\/\d{4}/.test(s)) {
    const parts = s.split('/');
    return new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]));
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
};

const formatDateISO = (date: Date | null) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
};

const getMesRef = (date: Date | null) => {
  if (!date) return '';
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  return `${y}-${m}`;
};

const km_prod_calc = (km: any) => {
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

const normalizePlate = (plate: string): string => {
  if (!plate) return '';
  return plate.toString().trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
};

const normalizeFrota = (fr: any): string => {
  if (fr === null || fr === undefined) return '';
  const s = String(fr).trim();
  const num = parseInt(s, 10);
  if (!isNaN(num)) return String(num);
  return s.toUpperCase();
};

const getVehicleID = (row: any, source: 'km' | 'fuel' = 'km') => {
  const plateVal = String(getVal(row, 'PLACA', 'VEICULO', 'VEÍCULO', 'PREFIXO') || '').trim().toUpperCase();
  const frotaVal = normalizeFrota(getVal(row, 'FROTA', 'Frota', 'CARRO'));
  
  let plate = plateVal;
  let frota = frotaVal;
  
  return { plate, displayPlate: plateVal, frota, operacao: 'TEST' };
};

async function simulate() {
  const [kmRes, combRes, veicRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(COMB_SHEET_URL).then(r => r.text()),
    fetch(VEIC_SHEET_URL).then(r => r.text()),
  ]);

  const kmRaw = parseCSV(kmRes);
  const combRaw = parseCSV(combRes);
  const veicRaw = parseCSV(veicRes);

  const kmData = kmRaw.map((row) => {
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
    const frota = normalizeFrota(getVal(row, 'FROTA', 'Frota')) || 'N/A';
    const placa = String(getVal(row, 'PLACA') || '').trim();
    return {
      PLACA: placa,
      DATA: dateStr,
      anoMes: anoMes,
      KM_INICIAL: kmIni,
      KM_FINAL: kmFin,
      KM_TOTAL: kmTotal,
      KM_PRODUTIVO: kmProd,
      FROTA: frota,
      isKMRecord: true
    };
  }).filter(r => r.anoMes === '2026-05'); // maio de 2026

  const byId = new Map<string, any>();
  kmData.forEach(row => {
    const id = row.PLACA || 'SEM PLACA';
    const existing = byId.get(id) || {
      id,
      placa: id,
      frota: row.FROTA || 'N/A',
      kmInicial: 999999999,
      kmFinal: 0,
      km: 0,
      kmTotal: 0,
      kmProdutivo: 0,
      kmProdutivoSum: 0,
      maxKmProdutivo: 0,
      litros: 0,
      valor: 0,
    };
    const tripKm = row.KM_TOTAL > 0 ? row.KM_TOTAL : ((row.KM_FINAL > row.KM_INICIAL && row.KM_INICIAL > 0) ? (row.KM_FINAL - row.KM_INICIAL) : 0);
    existing.kmTotal += tripKm;
    
    const prod = km_prod_calc(row);
    existing.kmProdutivoSum += prod;
    if (row.KM_INICIAL > 0 && row.KM_INICIAL < existing.kmInicial) existing.kmInicial = row.KM_INICIAL;
    if (row.KM_FINAL > existing.kmFinal) existing.kmFinal = row.KM_FINAL;
    
    byId.set(id, existing);
  });

  byId.forEach(v => {
    const rangeKm = (v.kmFinal > v.kmInicial && v.kmInicial > 0) ? (v.kmFinal - v.kmInicial) : 0;
    const finalKmTotal = v.kmTotal > 0 ? v.kmTotal : rangeKm;
    v.kmTotal = Math.round(finalKmTotal * 100) / 100;
    
    const finalKmProd = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : finalKmTotal;
    v.kmProdutivo = Math.round(finalKmProd * 100) / 100;
    v.km = v.kmProdutivo;
  });

  const targets = ['CZB5A23', 'CZB5A21', 'CZB5A49'];
  console.log("=== RESULTS ===");
  targets.forEach(p => {
    console.log(p, byId.get(p));
  });
}

simulate();
