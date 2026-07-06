const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';
const VEIC_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1UKMYrCErWztQXh7j4RHk9qAIJRMOEBvTjA-qV5JOerw/gviz/tq?tqx=out:csv&sheet=Info_BI';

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
  const [kmRes, combRes, veicRes] = await Promise.all([
    fetch(KM_SHEET_URL).then(r => r.text()),
    fetch(COMB_SHEET_URL).then(r => r.text()),
    fetch(VEIC_SHEET_URL).then(r => r.text()),
  ]);

  const kms = parseCSV(kmRes);
  const combs = parseCSV(combRes);
  const veics = parseCSV(veicRes);

  console.log("--- Searching 804 in LOGISTICA (KM) ---");
  const km804 = kms.filter(r => Object.values(r).some(v => String(v).trim() === '804'));
  console.log(`Found ${km804.length} rows.`);
  km804.slice(0, 5).forEach(r => console.log(JSON.stringify(r)));

  console.log("--- Searching 804 in Combustivel ---");
  const comb804 = combs.filter(r => Object.values(r).some(v => String(v).trim() === '804'));
  console.log(`Found ${comb804.length} rows.`);
  comb804.slice(0, 5).forEach(r => console.log(JSON.stringify(r)));

  console.log("--- Searching 804 in Info_BI (VEIC) ---");
  const veic804 = veics.filter(r => Object.values(r).some(v => String(v).trim() === '804'));
  console.log(`Found ${veic804.length} rows.`);
  veic804.slice(0, 5).forEach(r => console.log(JSON.stringify(r)));
}

test();
