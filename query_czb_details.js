import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';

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

async function run() {
  const [kmRes, combRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(COMB_SHEET_URL).then(r => r.text()),
  ]);

  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;
  const combDataRaw = Papa.parse(combRes, { header: true, skipEmptyLines: true }).data;

  const kms = kmDataRaw.map(row => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = dateObj ? dateObj.toISOString().split('T')[0] : 'INVALID';
    return {
      PLACA: String(getVal(row, 'PLACA', 'VEICULO') || '').trim().toUpperCase(),
      Frota: String(getVal(row, 'Frota', 'FROTA') || '').trim(),
      KM_INICIAL: parseNumberBR(getVal(row, 'KM_INICIAL', 'KM INICIAL'), true),
      KM_FINAL: parseNumberBR(getVal(row, 'KM_FINAL', 'KM FINAL'), true),
      KM_PRODUTIVO: parseNumberBR(getVal(row, 'KM_PRODUTIVO', 'KM PRODUTIVO'), true),
      DATA: dateStr,
      rawDate
    };
  }).filter(r => r.Frota === '5525' || r.PLACA === 'CZB5A23');

  const combs = combDataRaw.map(row => {
    const rawDate = getVal(row, 'DATA', 'DATA_HORA', 'DATA_TRANS_E_HORA', 'DATA_TRANSACAO', 'DATA_ABASTECIMENTO', 'DATA EMISSAO', 'DATA_EMISSAO', 'DATA_MOVIMENTO', 'DATA MOVIMENTO', 'DATA_REFERENCIA', 'DATA REFERENCIA', 'DT_MOVIM', 'DT MOVIM', 'DT_TRANS', 'DT TRANS', 'DATA DA COMPRA', 'DATA COMPRA', 'DATA_CAB', 'DATA CAB');
    const dateObj = parseDataAuto(rawDate);
    const dateStr = dateObj ? dateObj.toISOString().split('T')[0] : 'INVALID';
    return {
      PLACA: String(getVal(row, 'PLACA', 'VEICULO', 'CO_PLACA', 'PLACA_VEICULO', 'VEÍCULO') || '').trim().toUpperCase(),
      Frota: String(getVal(row, 'Frota', 'FROTA', 'PREFIXO', 'CARRO', 'NOME_VEICULO', 'NOME VEICULO') || '').trim(),
      LITROS: parseNumberBR(getVal(row, 'LITROS', 'Volume', 'QT_LITROS_C_P', 'QT_LITROS', 'LTS', 'LITRO', 'QUANTIDADE', 'LITRAGEM', 'VOL'), false),
      VALOR: parseNumberBR(getVal(row, 'VALOR', 'Valor Total', 'VR_TOTAL', 'VALOR_TOTAL', 'TOTAL', 'PRECO_TOTAL', 'PREÇO TOTAL', 'CUSTO', 'VALOR_ABASTECIMENTO', 'VALOR ABASTECIMENTO'), false),
      DATA: dateStr,
      rawDate,
      CARTAO: String(getVal(row, 'CARTAO', 'MATRICULA_CARTAO', 'CARTÃO', 'CARTÃO_ABASTECIMENTO', 'CARTAO ABASTECIMENTO') || '').trim()
    };
  }).filter(r => r.Frota === '5525' || r.PLACA === 'CZB5A23' || r.CARTAO === '6035740424881016');

  console.log("--- KM RECORDS FOR 5525 ---");
  kms.forEach((k, i) => console.log(`KM ${i}: Date=${k.DATA} | Ini=${k.KM_INICIAL} | Fin=${k.KM_FINAL} | Prod=${km_prod_calc(k)}`));

  console.log("\n--- FUEL RECORDS FOR 5525 ---");
  combs.sort((a,b) => a.DATA.localeCompare(b.DATA)).forEach((c, i) => console.log(`Fuel ${i}: Date=${c.DATA} | Liters=${c.LITROS} | Value=${c.VALOR} | Plate=${c.PLACA} | Frota=${c.Frota} | Card=${c.CARTAO}`));

  // Simulating competence proximity apportionment
  console.log("\n--- SIMULATION OF PROXIMITY MAPPING ---");
  const adjustedMap = new Map();
  const vKms = kms.map((k, index) => ({ km: k, index })).sort((a,b)=>a.km.DATA.localeCompare(b.km.DATA));
  const vCombs = combs.sort((a,b)=>a.DATA.localeCompare(b.DATA));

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
    console.log(`Supply Index ${idx} (Date ${supply.DATA}, Liters ${supply.LITROS}): mapped to ${groupItems.length} KM records. Total group KM is ${totalGroupKm}`);
    
    if (totalGroupKm > 0 && supply.LITROS > 0) {
      groupItems.forEach(item => {
        const dist = km_prod_calc(item.km);
        const ratio = dist / totalGroupKm;
        const adjLitros = supply.LITROS * ratio;
        
        const existing = adjustedMap.get(item.index) || { litros: 0, km: item.km };
        existing.litros += adjLitros;
        adjustedMap.set(item.index, existing);
      });
    }
  });

  console.log("\n--- SIMULATION RESULTS: KM Record Allocation ---");
  vKms.forEach(item => {
    const adj = adjustedMap.get(item.index);
    console.log(`KM index ${item.index} (Date ${item.km.DATA}, Ini ${item.km.KM_INICIAL}): Allocated Liters = ${adj?.litros ? adj.litros.toFixed(2) : 0}`);
  });
}

run().catch(console.error);
