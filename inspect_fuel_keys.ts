const COMB_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1k_sBpRhmokk02rhl72zSWC2j9U9jFBJjGfIbRs-dTPE/gviz/tq?tqx=out:csv&sheet=Combustivel';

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
  const res = await fetch(COMB_SHEET_URL).then(r => r.text());
  const data = parseCSV(res);
  console.log("Keys of first row of Fuel Sheet:", Object.keys(data[0]));
  console.log("First row of Fuel Sheet:", data[0]);
}

test();
