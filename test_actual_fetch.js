const axios = require('axios');

async function testFetch() {
  const url = 'https://docs.google.com/spreadsheets/d/1Tw2YN42YrMXqetgLbYwCdzO0jMNxTOwnR4l2oFVPp4M/gviz/tq?tqx=out:csv&sheet=LOGISTICA';
  try {
    const res = await axios.get(url);
    const csvText = res.data;
    
    // Parse CSV manually or simply
    const lines = csvText.split('\n');
    console.log('Total CSV lines:', lines.length);
    
    // Find headers
    const headers = lines[0].replace(/"/g, '').split(',');
    console.log('Headers:', headers);
    
    // Find rows for Placa CZB5A23 or Frota 5525
    const matches = [];
    for (let i = 1; i < lines.length; i++) {
      const line = lines[i];
      if (!line) continue;
      
      // Basic splitting matching quotes
      const cells = line.split('","').map(c => c.replace(/"/g, ''));
      const is5525 = line.includes('5525') || line.includes('CZB5A23');
      if (is5525) {
        matches.push({ lineIndex: i, cells });
      }
    }
    
    console.log(`Found ${matches.length} matching rows for 5525/CZB5A23:`);
    matches.forEach(m => {
      console.log(`Line ${m.lineIndex}:`, m.cells);
    });
  } catch (err) {
    console.error('Error fetching/parsing:', err.message);
  }
}

testFetch();
