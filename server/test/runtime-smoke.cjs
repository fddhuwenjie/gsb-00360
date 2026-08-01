// Runtime smoke: start built server, connect two WS clients, verify versioned
// incremental broadcast. Not part of the automated suite; used for a live check.
const { spawn } = require('child_process');
const WebSocket = require('ws');
const http = require('http');

const proc = spawn('node', ['dist/index.js'], { cwd: __dirname + '/..', env: { ...process.env } });
let ready = false;
proc.stdout.on('data', (d) => { if (String(d).includes('running')) ready = true; });
proc.stderr.on('data', (d) => process.stderr.write(d));

function get(path) {
  return new Promise((resolve, reject) => {
    http.get('http://localhost:8360' + path, (res) => {
      let body = '';
      res.on('data', (c) => (body += c));
      res.on('end', () => resolve({ status: res.statusCode, body }));
    }).on('error', reject);
  });
}
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

(async () => {
  for (let i = 0; i < 50 && !ready; i++) await wait(100);
  await wait(300);
  // Find a spreadsheet id from the seeded list.
  const list = JSON.parse((await get('/api/spreadsheets')).body);
  const id = list[0].id;
  console.log('spreadsheet id:', id);

  const snap = JSON.parse((await get(`/api/spreadsheets/${id}/snapshot`)).body);
  console.log('initial version:', snap.version, 'cell count:', snap.cells.length);

  const ws1 = new WebSocket(`ws://localhost:8360/ws?spreadsheet=${id}`);
  const ws2 = new WebSocket(`ws://localhost:8360/ws?spreadsheet=${id}`);
  const received = [];
  ws2.on('message', (m) => received.push(JSON.parse(m.toString())));

  await new Promise((r) => ws1.on('open', r));
  await new Promise((r) => ws2.on('open', r));
  await wait(200);

  ws1.send(JSON.stringify({ type: 'batch', op: {
    batchId: 'rt-1', clientId: 'ws1', baseVersion: snap.version,
    edits: [{ sheetId: 'sheet1', address: 'B2', value: '777', formula: null }],
  }}));
  await wait(400);

  const results = received.filter((m) => m.type === 'batch-result');
  console.log('ws2 got batch-result:', results.length, 'newVersion:', results[0]?.result?.version);
  console.log('recalculated nodes:', results[0]?.result?.recalculated);

  ws1.close(); ws2.close();
  proc.kill();
  const ok = results.length === 1 && results[0].result.version === snap.version + 1;
  console.log(ok ? 'RUNTIME SMOKE: PASS' : 'RUNTIME SMOKE: FAIL');
  process.exit(ok ? 0 : 1);
})().catch((e) => { console.error(e); proc.kill(); process.exit(1); });
