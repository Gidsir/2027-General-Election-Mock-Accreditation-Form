// One-off: convert the INEC mock accreditation polling unit list into per-state JS data files.
const fs = require('fs');
const path = require('path');

const CSV = path.join(__dirname, 'INEC_Mock_Accreditation_Polling_Units.csv');
const OUT = path.join(__dirname, 'data', 'pu');

function parseCSV(text) {
  const rows = [];
  let row = [], field = '', inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += c;
    } else if (c === '"') inQuotes = true;
    else if (c === ',') { row.push(field); field = ''; }
    else if (c === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (c === '\r') { /* skip */ }
    else field += c;
  }
  if (field.length || row.length) { row.push(field); rows.push(row); }
  return rows;
}

const rows = parseCSV(fs.readFileSync(CSV, 'utf8'));
const header = rows.shift();
console.log('header:', header.join(' | '));

const tree = {}; // state -> lga -> ward -> [[pu, code]]
let n = 0;
for (const r of rows) {
  if (r.length < 6) continue;
  const state = r[1].trim(), lga = r[2].trim(), ward = r[3].trim();
  const pu = r[4].trim(), code = r[5].trim();
  if (!state || !lga || !ward || !pu) continue;
  tree[state] = tree[state] || {};
  tree[state][lga] = tree[state][lga] || {};
  tree[state][lga][ward] = tree[state][lga][ward] || [];
  tree[state][lga][ward].push([pu, code]);
  n++;
}

const states = Object.keys(tree).sort();
console.log('states:', states.length, states.join(' | '));
console.log('rows used:', n, 'lgas:', states.reduce((a, s) => a + Object.keys(tree[s]).length, 0));

fs.mkdirSync(OUT, { recursive: true });
let total = 0;
const sizes = [];
for (const state of states) {
  const slug = state.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const body = 'window.__PU_DATA=window.__PU_DATA||{};window.__PU_DATA[' + JSON.stringify(state) + ']=' +
    JSON.stringify(tree[state]) + ';\n';
  fs.writeFileSync(path.join(OUT, slug + '.js'), body);
  const size = Buffer.byteLength(body);
  total += size;
  sizes.push([state, slug, Object.keys(tree[state]).length, size]);
}
sizes.sort((a, b) => b[3] - a[3]);
console.log('files:', sizes.length, 'total MB:', (total / 1048576).toFixed(2));
console.log('largest:', sizes.slice(0, 5).map(s => `${s[0]} ${(s[3] / 1024).toFixed(0)}KB`).join(', '));
console.log('smallest:', sizes.slice(-3).map(s => `${s[0]} ${(s[3] / 1024).toFixed(0)}KB`).join(', '));

const map = {};
for (const s of sizes) map[s[0]] = s[1];
