// Runtime check of branch REST endpoints against the built server.
const { spawn } = require('child_process');
const http = require('http');
const proc = spawn('node', ['dist/index.js'], { cwd: __dirname + '/..' });
proc.stderr.on('data', (d) => process.stderr.write(d));
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
function req(method, path, body) {
  return new Promise((resolve, reject) => {
    const data = body ? JSON.stringify(body) : null;
    const r = http.request('http://localhost:8360' + path, { method, headers: data ? { 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(data) } : {} },
      (res) => { let b=''; res.on('data',(c)=>b+=c); res.on('end',()=>resolve({status:res.statusCode, body:b})); });
    r.on('error', reject); if (data) r.write(data); r.end();
  });
}
(async () => {
  await wait(1200);
  const id = JSON.parse((await req('GET', '/api/spreadsheets')).body)[0].id;
  const snap = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body);
  // advance mainline once
  await req('POST', `/api/spreadsheets/${id}/batch`, { batchId:'mm1', clientId:'main', baseVersion:snap.version, edits:[{sheetId:'sheet1',address:'B2',value:'100',formula:null}] });
  const mainV = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;

  const create = await req('POST', `/api/spreadsheets/${id}/branches`, { name:'what-if', baseVersion: mainV });
  await req('POST', `/api/spreadsheets/${id}/branches/what-if/edit`, { batchId:'b1', edits:[{sheetId:'sheet1',address:'B2',value:'999',formula:null}] });
  const cmp = JSON.parse((await req('GET', `/api/spreadsheets/${id}/branches/what-if/compare`)).body);
  const mainAfterCompare = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;

  const merge = JSON.parse((await req('POST', `/api/spreadsheets/${id}/branches/what-if/merge`, { clientId:'merger' })).body);
  const mainAfterMerge = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;
  // duplicate merge
  const merge2 = JSON.parse((await req('POST', `/api/spreadsheets/${id}/branches/what-if/merge`, { clientId:'merger' })).body);
  const mainAfterMerge2 = JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).version;

  console.log('create:', JSON.stringify(create.body ? JSON.parse(create.body) : create));
  console.log('compare autoMergeable:', cmp.autoMergeable, 'conflicts:', cmp.conflicts);
  console.log('branch edit did NOT advance main:', mainV === mainAfterCompare);
  console.log('merge ok:', merge.ok, 'version:', merge.version, 'B2 on main:', JSON.parse((await req('GET', `/api/spreadsheets/${id}/snapshot`)).body).values['sheet1::B2'].value);
  console.log('duplicate merge no new version:', mainAfterMerge === mainAfterMerge2, 'duplicate flag:', merge2.duplicate);

  proc.kill();
  const ok = mainV === mainAfterCompare && merge.ok && mainAfterMerge === mainV + 1 && mainAfterMerge2 === mainAfterMerge && merge2.duplicate === true;
  console.log(ok ? 'BRANCH RUNTIME: PASS' : 'BRANCH RUNTIME: FAIL');
  process.exit(ok ? 0 : 1);
})().catch((e)=>{console.error(e);proc.kill();process.exit(1);});
