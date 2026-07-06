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
  const res = await fetch(VEIC_SHEET_URL).then(r => r.text());
  const data = parseCSV(res);
  console.log("Total Info_BI rows:", data.length);
  const targets = ['CZB5A23', 'CZB5A21', 'CZB5A49', '5525', '5527', '5535', 'COR0030', '183'];
  const filtered = data.filter(r => {
    return Object.values(r).some(v => targets.includes(String(v).trim().toUpperCase()));
  });
  console.log("Matching Info_BI Rows:");
  console.log(filtered);
}

test();
