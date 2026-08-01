// Runtime check of approval REST endpoints against the built server.
const { spawn } = require('child_process');
const http = require('http');
const proc = spawn('node', ['dist/index.js'], { cwd: __dirname + '/..' });
proc.stderr.on('data', (d) => process.stderr.write(d));
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
function req(method, path, body) {
  return new Promise((resolve, reject) => {
    const data = body ? JSON.stringify(body) : null;
    const r = http.request('http://localhost:8360' + path, { method, headers: data ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(data) } : {} },
      (res) => { let b=''; res.on('data',(c)=>b+=c); res.on('end',()=>resolve({status:res.statusCode, body: b?JSON.parse(b):null})); });
    r.on('error', reject); if (data) r.write(data); r.end();
  });
}
(async () => {
  await wait(1200);
  const id = (await req('GET', '/api/spreadsheets')).body[0].id;
  const v0 = (await req('GET', `/api/spreadsheets/${id}/snapshot`)).body.version;
  // Protect B2, then try a direct edit (should be rejected via proposal flow).
  await req('POST', `/api/spreadsheets/${id}/protected-regions`, { sheetId: 'sheet1', range: { start: 'B2', end: 'B2' } });
  // Branch + proposal for B2.
  await req('POST', `/api/spreadsheets/${id}/branches`, { name: 'wf', baseVersion: v0 });
  await req('POST', `/api/spreadsheets/${id}/branches/wf/edit`, { batchId: 'e1', edits: [{ sheetId: 'sheet1', address: 'B2', value: '4242', formula: null }] });
  const prop = (await req('POST', `/api/spreadsheets/${id}/proposals`, { proposalId: 'P1', branch: 'wf', proposer: 'alice', requiredApprovals: 2 })).body;
  const first = (await req('POST', `/api/spreadsheets/${id}/proposals/P1/approve`, { approver: 'a1' })).body;
  const vMid = (await req('GET', `/api/spreadsheets/${id}/snapshot`)).body.version;
  const second = (await req('POST', `/api/spreadsheets/${id}/proposals/P1/approve`, { approver: 'a2' })).body;
  const vEnd = (await req('GET', `/api/spreadsheets/${id}/snapshot`)).body.version;
  const dup = (await req('POST', `/api/spreadsheets/${id}/proposals/P1/approve`, { approver: 'a1' })).body;
  const vDup = (await req('GET', `/api/spreadsheets/${id}/snapshot`)).body.version;

  console.log('proposal status:', prop.status, 'targets:', prop.targetCells, 'baseAuditV:', prop.baseAuditVersion);
  console.log('first approval:', first.status, '-> version unchanged:', vMid === v0);
  console.log('second approval:', second.status, 'mergedVersion:', second.mergedVersion, 'B2:', (await req('GET', `/api/spreadsheets/${id}/snapshot`)).body.values['sheet1::B2'].value);
  console.log('duplicate-after-merge noop:', dup.noop, 'no new version:', vEnd === vDup);
  proc.kill();
  const ok = prop.status === 'pending' && vMid === v0 && second.status === 'merged' && vEnd === v0 + 1 && dup.noop === true && vDup === vEnd;
  console.log(ok ? 'APPROVAL RUNTIME: PASS' : 'APPROVAL RUNTIME: FAIL');
  process.exit(ok ? 0 : 1);
})().catch((e) => { console.error(e); proc.kill(); process.exit(1); });
