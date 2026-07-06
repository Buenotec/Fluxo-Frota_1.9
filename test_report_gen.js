import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';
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
    if (parts.length > 2) {
      str = str.replace(/\./g, '');
    } else if (parts[1].length === 3 && isKm) {
      str = str.replace(/\./g, '');
    }
  }
  return parseFloat(str) || 0;
};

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

const km_prod_calc = (km) => {
  const tripKm = (km.KM_FINAL > km.KM_INICIAL && km.KM_INICIAL > 0) ? (km.KM_FINAL - km.KM_INICIAL) : 0;
  if (km.KM_PRODUTIVO > 0) return km.KM_PRODUTIVO;
  if (km.KM_TOTAL > 0) return km.KM_TOTAL;
  if (tripKm > 0) return tripKm;
  return 0;
};

const getMesRef = (date) => {
  if (!date || isNaN(date.getTime())) return '';
  const mm = String(date.getMonth() + 1).padStart(2, '0');
  return mm;
};

const getVehicleID = (item, type) => {
  if (!item) return { plate: 'UNKNOWN', displayPlate: 'UNKNOWN', frota: 'N/A', operacao: 'N/A' };
  const rawPlate = String(getVal(item, 'PLACA', 'VEICULO', 'PLACA_VEICULO', 'PLACA VEICULO', 'PREFIXO') || '').trim().toUpperCase();
  const rawFrota = String(getVal(item, 'FROTA', 'Frota', 'PREFIXO', 'CARRO') || '').trim();
  const rawOperacao = String(getVal(item, 'OPERACAO', 'OPERAÇÃO', 'Operação') || '').trim().toUpperCase();

  // Simplified lookup representing what App.tsx maps
  let plate = 'UNKNOWN';
  if (rawPlate === 'CZB5A23' || rawFrota === '5525' || rawPlate === 'COR0007') {
    plate = 'CZB5A23';
  } else {
    plate = rawPlate || rawFrota || 'UNKNOWN';
  }

  return {
    plate,
    displayPlate: plate,
    frota: rawFrota || '5525',
    operacao: rawOperacao || 'CITROSUCO MG'
  };
};

async function run() {
  const [kmRes, combRes, veicRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(COMB_SHEET_URL).then(r => r.text()),
    fetch(VEIC_SHEET_URL).then(r => r.text()),
  ]);

  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;
  const combDataRaw = Papa.parse(combRes, { header: true, skipEmptyLines: true }).data;

  // Process raw data exactly as App.tsx does
  const kmData = kmDataRaw.map(row => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = dateObj ? dateObj.toISOString().split('T')[0] : '';
    return {
      PLACA: String(getVal(row, 'PLACA', 'VEICULO') || '').trim().toUpperCase(),
      FROTA: String(getVal(row, 'Frota', 'FROTA') || '').trim(),
      KM_INICIAL: parseNumberBR(getVal(row, 'KM_INICIAL', 'KM INICIAL'), true),
      KM_FINAL: parseNumberBR(getVal(row, 'KM_FINAL', 'KM FINAL'), true),
      KM_PRODUTIVO: parseNumberBR(getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO'), true),
      DATA: dateStr,
      anoMes: dateObj ? `${dateObj.getFullYear()}-${String(dateObj.getMonth() + 1).padStart(2, '0')}` : ''
    };
  }).filter(item => item.PLACA && item.DATA);

  const combData = combDataRaw.map(row => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA', 'DATA_TRANS_E_HORA');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = dateObj ? dateObj.toISOString().split('T')[0] : '';
    return {
      PLACA: String(getVal(row, 'PLACA', 'VEICULO') || '').trim().toUpperCase(),
      FROTA: String(getVal(row, 'Frota', 'FROTA') || '').trim(),
      LITROS: parseNumberBR(getVal(row, 'LITROS', 'Volume'), false),
      VALOR: parseNumberBR(getVal(row, 'VALOR', 'Valor Total'), false),
      DATA: dateStr,
      CARTAO: String(getVal(row, 'CARTAO', 'CARTÃO') || '').trim()
    };
  }).filter(item => item.PLACA && item.DATA);

  // 1. Group by vehicle for proximity apportionment
  const kmByVehicle = new Map();
  kmData.forEach((k, index) => {
    const { plate: id } = getVehicleID(k, 'km');
    const list = kmByVehicle.get(id) || [];
    list.push({ km: k, index });
    kmByVehicle.set(id, list);
  });

  const combByVehicle = new Map();
  combData.forEach(c => {
    const { plate: id } = getVehicleID(c, 'fuel');
    const list = combByVehicle.get(id) || [];
    list.push(c);
    combByVehicle.set(id, list);
  });

  const adjustedMap = new Map();
  const allVehicleIds = new Set([...kmByVehicle.keys(), ...combByVehicle.keys()]);

  allVehicleIds.forEach(vehicleId => {
    const vKms = (kmByVehicle.get(vehicleId) || []).sort((a,b) => a.km.DATA.localeCompare(b.km.DATA));
    const vCombs = (combByVehicle.get(vehicleId) || []).sort((a,b) => a.DATA.localeCompare(b.DATA));

    if (vKms.length === 0 || vCombs.length === 0) return;

    const fuelGroups = new Map();
    let fuelPtr = 0;

    vKms.forEach(item => {
      const kmDate = parseDataAuto(item.km.DATA);
      if (!kmDate) return;

      while (fuelPtr < vCombs.length - 1) {
        const fDate = parseDataAuto(vCombs[fuelPtr].DATA);
        if (fDate && fDate >= kmDate) break;
        fuelPtr++;
      }

      const list = fuelGroups.get(fuelPtr) || [];
      list.push(item);
      fuelGroups.set(fuelPtr, list);
    });

    vCombs.forEach((supply, idx) => {
      const groupItems = fuelGroups.get(idx) || [];
      const totalGroupKm = groupItems.reduce((acc, item) => acc + km_prod_calc(item.km), 0);
      
      if (totalGroupKm > 0 && supply.LITROS > 0) {
        groupItems.forEach(item => {
          const dist = km_prod_calc(item.km);
          const ratio = dist / totalGroupKm;
          const adjLitros = supply.LITROS * ratio;
          const adjValor = supply.VALOR * ratio;
          
          const existing = adjustedMap.get(item.index) || { litros: 0, valor: 0 };
          adjustedMap.set(item.index, {
            litros: existing.litros + adjLitros,
            valor: existing.valor + adjValor,
            cartao: supply.CARTAO,
            supplyDate: supply.DATA
          });
        });
      }
    });
  });

  // 2. Build allMergedData
  const kmMerged = kmData.map((km, index) => {
    const { plate: id, displayPlate, frota, operacao } = getVehicleID(km, 'km');
    const adj = adjustedMap.get(index);
    const km_prod = km_prod_calc(km);
    return {
      id: Math.random(),
      isKMRecord: true,
      PLACA: id,
      DISPLAY_PLACA: displayPlate,
      DATA: km.DATA,
      parsedDate: parseDataAuto(km.DATA),
      KM_INICIAL: km.KM_INICIAL || 0,
      KM_FINAL: km.KM_FINAL || 0,
      KM_TOTAL: km.KM_FINAL > km.KM_INICIAL ? km.KM_FINAL - km.KM_INICIAL : 0,
      KM_PRODUTIVO: km_prod,
      LITROS: adj?.litros || 0,
      VALOR: adj?.valor || 0,
      KML: adj?.litros > 0 ? km_prod / adj.litros : 0,
      FROTA: frota,
      OPERACAO: operacao,
      CARTAO: adj?.cartao || ''
    };
  });

  const fuelMerged = combData.map(c => {
    const { plate: id, displayPlate, frota, operacao } = getVehicleID(c, 'fuel');
    return {
      id: Math.random(),
      isKMRecord: false,
      PLACA: id,
      DISPLAY_PLACA: displayPlate,
      DATA: c.DATA,
      parsedDate: parseDataAuto(c.DATA),
      KM_INICIAL: 0,
      KM_FINAL: 0,
      KM_TOTAL: 0,
      KM_PRODUTIVO: 0,
      LITROS: c.LITROS,
      VALOR: c.VALOR,
      KML: 0,
      FROTA: frota,
      OPERACAO: operacao,
      CARTAO: c.CARTAO
    };
  });

  const allMergedData = [...kmMerged, ...fuelMerged];

  // 3. Filter mergedData
  const filterYear = ['2026'];
  const filterMonth = ['05']; // May

  const mergedData = allMergedData.filter(row => {
    const d = row.parsedDate;
    if (!d) return false;

    const rowYear = String(d.getFullYear());
    const rowMonth = String(d.getMonth() + 1).padStart(2, '0');

    const matchYear = filterYear.length === 0 || filterYear.includes(rowYear);
    const matchMonth = filterMonth.length === 0 || filterMonth.includes(rowMonth);

    // Filter by CZB5A23 specifically to see
    if (row.PLACA !== 'CZB5A23') return false;

    return matchYear && matchMonth;
  });

  console.log(`\nFiltered mergedData count for CZB5A23: ${mergedData.length}`);
  mergedData.forEach((row, i) => {
    console.log(`Row ${i}: KMRecord=${row.isKMRecord} | Date=${row.DATA} | Ini=${row.KM_INICIAL} | Fin=${row.KM_FINAL} | Prod=${row.KM_PRODUTIVO} | Liters=${row.LITROS}`);
  });

  // 4. Generate consolidatedReportData
  const byId = new Map();
  const kmRecords = mergedData.filter(r => r.isKMRecord);
  const fuelRecords = mergedData.filter(r => !r.isKMRecord);

  kmRecords.forEach(row => {
    const id = row.PLACA;
    const existing = byId.get(id) || {
      id,
      placa: id,
      frota: row.FROTA,
      operacao: row.OPERACAO,
      kmInicial: 999999999,
      kmFinal: 0,
      kmTotal: 0,
      kmProdutivo: 0,
      kmProdutivoSum: 0,
      litros: 0,
      valor: 0
    };

    const tripKm = row.KM_TOTAL;
    existing.kmTotal += tripKm;
    existing.kmProdutivoSum += row.KM_PRODUTIVO;

    if (row.KM_INICIAL > 0 && row.KM_INICIAL < existing.kmInicial) existing.kmInicial = row.KM_INICIAL;
    if (row.KM_FINAL > existing.kmFinal) existing.kmFinal = row.KM_FINAL;

    byId.set(id, existing);
  });

  // Finalize stats
  byId.forEach(v => {
    const rangeKm = (v.kmFinal > v.kmInicial && v.kmInicial > 0) ? (v.kmFinal - v.kmInicial) : 0;
    const finalKmProd = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : (v.kmTotal > 0 ? v.kmTotal : rangeKm);
    const finalKmTotal = v.kmProdutivoSum > 0 ? v.kmProdutivoSum : (v.kmTotal > 0 ? v.kmTotal : rangeKm);

    v.kmTotal = finalKmTotal;
    v.kmProdutivo = finalKmProd;

    console.log(`\nCONSOLIDATED REPORT RESULT for ${v.placa}:`);
    console.log(`  kmInicial: ${v.kmInicial}`);
    console.log(`  kmFinal: ${v.kmFinal}`);
    console.log(`  kmProdutivoSum: ${v.kmProdutivoSum}`);
    console.log(`  kmTotal: ${v.kmTotal}`);
    console.log(`  kmProdutivo: ${v.kmProdutivo}`);
  });
}

run().catch(console.error);
