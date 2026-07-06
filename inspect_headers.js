import fetch from 'node-fetch';
import Papa from 'papaparse';

const KM_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';

async function run() {
  const kmRes = await fetch(KM_SHEET_URL).then(r => r.text());
  const kmDataRaw = Papa.parse(kmRes, { header: true, skipEmptyLines: true }).data;

  // Let's print keys of the first row
  console.log("Keys of first row of KM sheet:", Object.keys(kmDataRaw[0]));
  
  // Let's filter for Frota 5525 and print the entire row object for the first few
  const rows5525 = kmDataRaw.filter(row => String(row.Frota || row.FROTA || '').trim() === '5525');
  console.log("\nRows for Frota 5525:");
  console.log(rows5525.slice(0, 3));
}

run().catch(e => console.error(e));
