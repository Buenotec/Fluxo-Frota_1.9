const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';

const parseNumberBR = (val: any) => {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return val;
  let str = String(val).trim().replace(/R\$/g, '').replace(/\s/g, '');
  if (!str) return 0;
  if (str.includes(',') && str.includes('.')) {
    str = str.replace(/\./g, '').replace(',', '.');
  } else if (str.includes(',')) {
    str = str.replace(',', '.');
  } else if (str.includes('.')) {
    str = str.replace(/\./g, ''); // assume thousands separator
  }
  const num = parseFloat(str.replace(/[^\d.-]/g, ''));
  return isNaN(num) ? 0 : num;
};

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

async function test() {
  const res = await fetch(KM_SHEET_URL).then(r => r.text());
  const data = parseCSV(res);
  
  const targets = ['CZB5A23', 'CZB5A21', 'CZB5A49', '5525', '5527', '5535'];
  
  const filtered = data.filter(r => {
    const pl = String(r['Placa'] || '').trim().toUpperCase();
    const fr = String(r['Frota'] || '').trim().toUpperCase();
    // Filter for May (DATA has format YYYY-MM-DD)
    const dt = String(r['Data'] || '');
    const isMay = dt.startsWith('2026-05');
    return isMay && (targets.includes(pl) || targets.includes(fr));
  });
  
  console.log(`Found ${filtered.length} total rows in May for those vehicles.`);
  
  const groups: Record<string, any[]> = {};
  filtered.forEach(r => {
    let pl = String(r['Placa'] || r['VEICULO'] || '').trim().toUpperCase();
    if (!pl) pl = String(r['Frota'] || '').trim().toUpperCase();
    
    if (!groups[pl]) groups[pl] = [];
    groups[pl].push(r);
  });
  
  Object.keys(groups).forEach(pl => {
    console.log(`\nVEHICLE: ${pl}`);
    let sumProd = 0;
    let sumDiff = 0;
    let minIni = Infinity;
    let maxFin = -Infinity;
    
    // Sort by Date then KM_INICIAL to keep chronological order
    const registros = groups[pl].sort((a,b) => {
      const da = (a['Data'] || '') + '_' + String(a['KM Inicial']).padStart(10, '0');
      const db = (b['Data'] || '') + '_' + String(b['KM Inicial']).padStart(10, '0');
      return da.localeCompare(db);
    });

    registros.forEach((r, idx) => {
      const dataStr = r['Data'] || '';
      const ini = parseNumberBR(r['KM Inicial']);
      const fin = parseNumberBR(r['KM Final']);
      const prod = parseNumberBR(r['KM Produtivo']);
      const diff = fin > ini && ini > 0 ? (fin - ini) : 0;
      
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
