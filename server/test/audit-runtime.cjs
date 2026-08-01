// Runtime check of audit REST endpoints against the built server.
const { spawn } = require('child_process');
const http = require('http');

const proc = spawn('node', ['dist/index.js'], { cwd: __dirname + '/..' });
proc.stderr.on('data', (d) => process.stderr.write(d));
const wait = (ms) => new Promise((r) => setTimeout(r, ms));

function req(method, path, body) {
  return new Promise((resolve, reject) => {
    const data = body ? JSON.stringify(body) : null;
    const r = http.request('http://localhost:8360' + path, {
      method, headers: data ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(data) } : {},
    }, (res) => { let b = ''; res.on('data', (c) => (b += c)); res.on('end', () => resolve({ status: res.statusCode, body: b })); });
    r.on('error', reject);
    if (data) r.write(data);
    r.end();
  });
}

(async () => {
  await wait(1200);
  const id = JSON.parse((await req('GET', '/api/spreadsheets')).body)[0].id;
  const snap = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body);
  console.log('start version:', snap.version);

  // Two batches via REST.
  await req('POST', `/api/spreadsheets/${id}/batch`, { batchId: 'rb1', clientId: 'raw-client-xyz', baseVersion: snap.version, edits: [{ sheetId: 'sheet1', address: 'B2', value: '500', formula: null }] });
  await req('POST', `/api/spreadsheets/${id}/batch`, { batchId: 'rb2', clientId: 'raw-client-xyz', baseVersion: snap.version + 1, edits: [{ sheetId: 'sheet1', address: 'Z1', value: '', formula: '=B2+1' }] });
  // Duplicate batch -> must NOT add an audit version.
  await req('POST', `/api/spreadsheets/${id}/batch`, { batchId: 'rb1', clientId: 'raw-client-xyz', baseVersion: snap.version, edits: [{ sheetId: 'sheet1', address: 'B2', value: '500', formula: null }] });

  const audit = JSON.parse((await req('GET', `/api/spreadsheets/${id}/audit?offset=0&limit=10`)).body);
  console.log('audit total:', audit.total, 'newest version:', audit.entries[0].version, 'author:', audit.entries[0].author);
  console.log('author desensitized (no raw id):', !JSON.stringify(audit).includes('raw-client-xyz'));

  const liveBefore = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;
  const view = JSON.parse((await req('GET', `/api/spreadsheets/${id}/versions/1/view`)).body);
  const liveAfter = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;
  console.log('view@1 liveVersion:', view.liveVersion, 'live unchanged:', liveBefore === liveAfter);
  console.log('view@1 Z1 present:', view.values['sheet1::Z1'] !== undefined, '(should be false, added at v2)');

  const exp = JSON.parse((await req('GET', `/api/spreadsheets/${id}/audit/export`)).body);
  console.log('export entries:', exp.entries.length, 'initialCells:', exp.initialCells.length);

  proc.kill();
  const ok = audit.total === 2 && !JSON.stringify(audit).includes('raw-client-xyz') && liveBefore === liveAfter && view.values['sheet1::Z1'] === undefined;
  console.log(ok ? 'AUDIT RUNTIME: PASS' : 'AUDIT RUNTIME: FAIL');
  process.exit(ok ? 0 : 1);
})().catch((e) => { console.error(e); proc.kill(); process.exit(1); });
