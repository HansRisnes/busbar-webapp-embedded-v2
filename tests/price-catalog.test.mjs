import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { spawn } from 'node:child_process';
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import AdmZip from 'adm-zip';
import { chromium } from 'playwright';
import priceCatalogModule from '../server/price-catalog.js';

const { SOURCE_NAMES, parseCsv, parseSupplierWorkbook, convertPrices, createPriceCatalog } = priceCatalogModule;
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const escapeXml = value => String(value).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

function workbook(products, currency = 'NOK'){
  const zip = new AdmZip();
  const text = (cell, value) => `<c r="${cell}" t="inlineStr"><is><t>${escapeXml(value)}</t></is></c>`;
  const number = (cell, value) => value == null ? '' : `<c r="${cell}"><v>${value}</v></c>`;
  zip.addFile('xl/workbook.xml', Buffer.from('<workbook><sheets><sheet name="Listino" r:id="prices"/><sheet name="OFFER" r:id="offer"/></sheets></workbook>'));
  zip.addFile('xl/_rels/workbook.xml.rels', Buffer.from('<Relationships><Relationship Id="prices" Target="worksheets/sheet7.xml"/><Relationship Id="offer" Target="worksheets/sheet3.xml"/></Relationships>'));
  const rows = [`<row r="1">${text('C1', 'Reference')}${text('E1', 'RCP IP68')}${text('F1', 'XCM/XCP')}</row>`];
  products.forEach((product, index)=>{
    const row = index + 2;
    rows.push(`<row r="${row}">${text(`C${row}`, `ZU-${product.code}`)}${number(`E${row}`, product.rcp)}${number(`F${row}`, product.xcp)}</row>`);
  });
  zip.addFile('xl/worksheets/sheet7.xml', Buffer.from(`<worksheet><sheetData>${rows.join('')}</sheetData></worksheet>`));
  zip.addFile('xl/worksheets/sheet3.xml', Buffer.from(`<worksheet><sheetData><row r="3">${text('K3', 'RCP IP68')}${text('L3', 'XCM/XCP')}</row><row r="4">${text('K4', currency)}${text('L4', currency)}</row></sheetData></worksheet>`));
  return zip.toBuffer();
}

test('supplier conversion uses exact codes and NOK columns, changing only price cells', ()=>{
  const csv = 'code,qty,price,desc_text,ampere,ledere\r\nSHARED,4,12,"Main, part",630,3F+N\r\nSHARED-3W,2,24,Variant,630,3F+PE\r\n';
  const files = Object.fromEntries(SOURCE_NAMES.map(name=>[name, csv]));
  const supplier = parseSupplierWorkbook(workbook([
    { code: 'SHARED', rcp: 10.1234, xcp: 20.1234 },
    { code: 'SHARED-3W', rcp: 11, xcp: 21 },
    { code: 'SHARED', rcp: 10.1234, xcp: 20.1234 }
  ]));
  assert.equal(supplier.duplicateRows, 1);
  const result = convertPrices(files, supplier);
  assert.equal(result.blockedRows, 0);
  for (const name of SOURCE_NAMES){
    const original = parseCsv(csv).rows;
    const converted = parseCsv(result.files[name]).rows;
    assert.equal(converted[1][2], name === SOURCE_NAMES[2] ? '10.1234' : '20.1234');
    assert.equal(converted[2][2], name === SOURCE_NAMES[2] ? '11' : '21');
    for (let index = 1; index < converted.length; index++){
      assert.deepEqual(converted[index].filter((_, column)=>column !== 2), original[index].filter((_, column)=>column !== 2));
    }
  }
  const missing = convertPrices(files, parseSupplierWorkbook(workbook([{code:'SHARED',rcp:1,xcp:2}])));
  assert.equal(missing.blockedRows, 3, 'A suffix must never be dropped to obtain a match');
  assert.throws(()=>parseSupplierWorkbook(workbook([{code:'A',rcp:1,xcp:2}], 'EUR')), /NOK/);
  assert.throws(()=>parseSupplierWorkbook(workbook([{code:'A',rcp:1,xcp:2},{code:'A',rcp:3,xcp:2}])) , /Ulike priser/);
  assert.throws(()=>parseSupplierWorkbook(Buffer.from('invalid')), /gyldig Excel/);
});

test('supplier XML reads shared and inline rich text across UTF-8 chunks and ignores cached formula prices', ()=>{
  const zip = new AdmZip(workbook([]));
  zip.addFile('xl/sharedStrings.xml', Buffer.from('<sst><si><t>Reference</t></si><si><t>RCP IP68</t></si><si><t>XCM/XCP</t></si><si><r><t>ZU-</t></r><r><t>BL\u00c5 &amp; GR\u00d8NN</t></r><rPh><t>ignored</t></rPh></si></sst>'));
  const start = '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>'
    + '<x:row r="1"><x:c r="C1" t="s"><x:v>0</x:v></x:c><x:c r="E1" t="s"><x:v>1</x:v></x:c><x:c r="F1" t="s"><x:v>2</x:v></x:c></x:row>'
    + '<x:row r="2"><x:c r="C2" t="s"><x:v>3</x:v></x:c><x:c r="E2"><x:f>SUM(A1:A2)</x:f><x:v>999</x:v></x:c><x:c r="F2"><x:v>12.34567</x:v></x:c></x:row>'
    + '<x:row r="3"><x:c r="C3" t="inlineStr"><x:is><x:r><x:t>';
  const padding = ' '.repeat(64 * 1024 - 1 - Buffer.byteLength(start));
  zip.updateFile('xl/worksheets/sheet7.xml', Buffer.from(start + padding
    + '\u00d8VRE</x:t></x:r><x:r><x:t>-\u00c5</x:t></x:r></x:is></x:c><x:c r="E3"><x:v>20</x:v></x:c><x:c r="F3"><x:v>30</x:v></x:c></x:row></x:sheetData></x:worksheet>'));
  const result = parseSupplierWorkbook(zip.toBuffer());
  assert.equal(result.prices.size, 2);
  assert.deepEqual(result.prices.get('BL\u00c5 & GR\u00d8NN'), {rcp:null,xcp:12.3457});
  assert.deepEqual(result.prices.get('\u00d8VRE-\u00c5'), {rcp:20,xcp:30});
});

test('supplier XML rejects DTDs, undefined entities, malformed tails and external worksheets', ()=>{
  const file = workbook([{code:'A',rcp:1,xcp:2}]);
  const worksheet = 'xl/worksheets/sheet7.xml';
  for (const corrupt of [
    xml => '<!DOCTYPE worksheet [<!ENTITY injected "999">]>' + xml,
    xml => xml.replace('ZU-A', '&undefined;'),
    xml => xml.replace('</sheetData>', '</broken>'),
    xml => xml + '<unfinished'
  ]){
    const zip = new AdmZip(file);
    zip.updateFile(worksheet, Buffer.from(corrupt(zip.readAsText(worksheet))));
    assert.throws(()=>parseSupplierWorkbook(zip.toBuffer()), /ugyldig XML/);
  }
  const external = new AdmZip(file);
  external.updateFile('xl/_rels/workbook.xml.rels', Buffer.from('<Relationships><Relationship Id="prices" TargetMode="External" Target="https://example.com/prices.xml"/><Relationship Id="offer" Target="worksheets/sheet3.xml"/></Relationships>'));
  assert.throws(()=>parseSupplierWorkbook(external.toBuffer()), /mangler arket Listino/);
});

test('large supplier workbook previews and activates repeatedly with a 64 MB JS heap', {timeout:30000}, async t=>{
  const directory = await mkdtemp(join(tmpdir(), 'busbar-price-memory-'));
  t.after(()=>rm(directory,{recursive:true,force:true}));
  const filename = join(directory, 'prices.xlsx');
  await writeFile(filename, workbook(Array.from({length:67000}, (_, index)=>({code:`ITEM-${index}`,rcp:index+1,xcp:index+2}))));
  for (const name of SOURCE_NAMES){
    await writeFile(join(directory, name), 'code,qty,price,desc_text\nITEM-0,5,20,Item\n');
  }
  const script = `
    const fs = require('fs');
    const { createPriceCatalog, SOURCE_NAMES } = require(process.argv[1]);
    (async()=>{
      const file = fs.readFileSync(process.argv[2]);
      const catalog = createPriceCatalog({sourceDir:process.argv[3],runtimeDir:process.argv[3]});
      const preview = await catalog.preview(file, 'prices.xlsx');
      await catalog.activate(file, {filename:'prices.xlsx',revision:preview.baseRevision,digest:preview.digest});
      const next = await catalog.preview(file, 'prices.xlsx');
      const current = await catalog.current();
      console.log(JSON.stringify({products:preview.supplierProducts,changed:preview.changes.length,
        repeatedChanges:next.changes.length,canImport:next.canImport,
        rcp:current.files[SOURCE_NAMES[2]],xcp:current.files[SOURCE_NAMES[0]]}));
    })().catch(error=>{console.error(error);process.exitCode=1;});
  `;
  const child = spawn(process.execPath, ['--max-old-space-size=64','-e',script,join(root,'server','price-catalog.js'),filename,directory], {stdio:['ignore','pipe','pipe']});
  t.after(()=>child.kill());
  let output = '', errors = '';
  child.stdout.on('data', data=>{output+=data;});
  child.stderr.on('data', data=>{errors+=data;});
  const code = await new Promise((resolve,reject)=>{child.once('error',reject);child.once('close',resolve);});
  assert.equal(code, 0, errors);
  const result = JSON.parse(output);
  assert.equal(result.products, 67000);
  assert.equal(result.changed, 3);
  assert.equal(result.repeatedChanges, 0);
  assert.equal(result.canImport, false);
  assert.match(result.rcp, /ITEM-0,5,1,Item/);
  assert.match(result.xcp, /ITEM-0,5,2,Item/);
});

test('price catalog activation is atomic, revision-checked, backed up and persistent', async t=>{
  const directory = await mkdtemp(join(tmpdir(), 'busbar-price-store-'));
  t.after(()=>rm(directory, {recursive:true,force:true}));
  for (const name of SOURCE_NAMES){
    await writeFile(join(directory, name), 'code,qty,price,desc_text\nA,5,20,Item\n');
  }
  const catalog = createPriceCatalog({sourceDir:directory,runtimeDir:directory});
  const file = workbook([{code:'A',rcp:10,xcp:15}]);
  const preview = await catalog.preview(file, 'prices.xlsx');
  assert.equal(preview.canImport, true);
  assert.equal((await catalog.current()).importedAt, null, 'Preview must not activate prices');
  await assert.rejects(catalog.activate(file, {filename:'prices.xlsx',revision:'wrong',digest:preview.digest}), /ny forh\u00e5ndsvisning/);
  await assert.rejects(catalog.activate(file, {filename:'prices.xlsx',revision:preview.baseRevision,digest:'wrong'}), /ny forh\u00e5ndsvisning/);
  await catalog.activate(file, {filename:'prices.xlsx',revision:preview.baseRevision,digest:preview.digest});
  const restarted = createPriceCatalog({sourceDir:directory,runtimeDir:directory});
  assert.equal((await restarted.current()).files[SOURCE_NAMES[2]], 'code,qty,price,desc_text\r\nA,5,10,Item\r\n');
  assert.equal((await readdir(join(directory, 'price-catalog-history'))).length, 1);
  assert.match(await readFile(join(directory, SOURCE_NAMES[2]), 'utf8'), /A,5,20/, 'Original CSV must remain untouched');
  await assert.rejects(catalog.activate(file, {filename:'prices.xlsx',revision:preview.baseRevision,digest:preview.digest}), /ny forh\u00e5ndsvisning/);
});

test('admin uploads and activates prices while calculator preserves every RCP BOM quantity', async t=>{
  const directory = await mkdtemp(join(tmpdir(), 'busbar-price-api-'));
  const email = 'catalog-import@busbar.no', secret = 'price-import-test-secret';
  const createdAt = new Date().toISOString();
  await writeFile(join(directory, 'user-auth.json'), JSON.stringify({users:{[email]:{email,appRole:'standard',profile:{name:'Import tester'}}}}));
  await writeFile(join(directory, 'project-archive.json'), JSON.stringify({users:{[email]:{email,updatedAt:createdAt,projects:[{id:'price-test',name:'Price test',projectOwnerEmail:email,createdAt,updatedAt:createdAt,lines:[]}]}}}));
  const portServer = createServer();
  await new Promise(resolve=>portServer.listen(0,'127.0.0.1',resolve));
  const port = portServer.address().port;
  await new Promise(resolve=>portServer.close(resolve));
  const child = spawn(process.execPath, ['server/mail.js'], {
    cwd:root, env:{...process.env,DATA_DIR:directory,PORT:String(port),AUTH_TOKEN_SECRET:secret,ADMIN_USERNAME:'import-admin',ADMIN_PASSWORD:'import-password',CORS_ALLOWED_ORIGINS:`http://127.0.0.1:${port}`},
    stdio:['ignore','pipe','pipe']
  });
  let log = '';
  child.stdout.on('data', data=>{log+=data;}); child.stderr.on('data', data=>{log+=data;});
  t.after(async()=>{child.kill();await rm(directory,{recursive:true,force:true});});
  const base = `http://127.0.0.1:${port}`;
  let ready = false;
  for (let attempt=0;attempt<120;attempt++){
    if (child.exitCode !== null) break;
    try {if ((await fetch(`${base}/api/market-data`)).ok){ready=true;break;}}catch{}
    await delay(100);
  }
  assert.ok(ready, log);
  const now = Math.floor(Date.now()/1000);
  const payload = Buffer.from(JSON.stringify({email,iat:now,exp:now+3600})).toString('base64url');
  const token = `${payload}.${createHmac('sha256',secret).update(payload).digest('base64url')}`;
  const baselineResponse = await fetch(`${base}/api/price-catalog`, {headers:{Authorization:`Bearer ${token}`}});
  assert.equal(baselineResponse.status, 200, `${await baselineResponse.text()}\n${log}`);
  const products = new Map();
  for (const name of SOURCE_NAMES){
    const {rows} = parseCsv(await readFile(join(root,'data',name),'utf8'));
    const codeIndex=rows[0].indexOf('code'),priceIndex=rows[0].indexOf('price'),descIndex=rows[0].indexOf('desc_text');
    for (const row of rows.slice(1)){
      if (!row[codeIndex] || !row[descIndex] || !(Number(row[priceIndex])>0)) continue;
      const code=row[codeIndex];
      if (!products.has(code)) products.set(code,{code});
      products.get(code)[name===SOURCE_NAMES[2]?'rcp':'xcp']=100+products.size;
    }
  }
  const file = workbook([...products.values()]);
  const unauthorized = await fetch(`${base}/api/admin/price-catalog/preview?filename=prices.xlsx`, {
    method:'POST',headers:{Authorization:`Bearer ${token}`,'Content-Type':'application/octet-stream'},body:file
  });
  assert.equal(unauthorized.status,401);
  const browser = await chromium.launch({headless:true});
  t.after(()=>browser.close());
  const page = await browser.newPage({viewport:{width:1440,height:1000}});
  const browserErrors = [];
  page.on('pageerror', error=>browserErrors.push(error.message));
  await page.addInitScript(({email,token})=>sessionStorage.setItem('busbar.auth.session.v1',JSON.stringify({loggedIn:true,username:email,token})),{email,token});
  const calculate = async()=>{
    await page.locator('#calcBtn').click();
    await page.locator('#status').getByText('OK',{exact:true}).waitFor();
    return page.locator('#bomTbl tbody tr').evaluateAll(rows=>rows.map(row=>Array.from(row.cells,cell=>cell.textContent)));
  };
  const setup = async()=>{
    await page.goto(`${base}/calculator.html?project=price-test`);
    try {
      await page.waitForFunction(()=>/CSV lastet|Feil CSV/.test(document.getElementById('status')?.textContent || ''), null, {timeout:10000});
    } catch (error){
      throw new Error(`${error.message}; status=${await page.locator('#status').textContent()}; browser=${browserErrors.join('; ')}; server=${log}`);
    }
    assert.match(await page.locator('#status').textContent(), /CSV lastet/);
    await page.locator('#series').selectOption('RCP-IP68');
    await page.locator('#meter').fill('7');
    await page.locator('#v90h').fill('1'); await page.locator('#v90v').fill('1');
    await page.locator('#startEl').selectOption('board_feed'); await page.locator('#sluttEl').selectOption('board_feed');
    await page.locator('#lineNumberInput').fill('IMPORT-TEST');
  };
  const configurations=[];
  for(const amp of ['630','800','1000','1250','1600','2000','2500','3200','4000','5000']){
    for(const ledere of ['3F+N','3F+N+PE'])configurations.push({amp,ledere});
  }
  await setup();
  const quantities=new Map();
  for(const config of configurations){
    await page.locator('#ampSelect').selectOption(config.amp); await page.locator('#ledere').selectOption(config.ledere);
    const rows=await calculate();
    quantities.set(`${config.amp}/${config.ledere}`,rows.map(cells=>cells.slice(0,6)));
  }
  const admin = await browser.newPage();
  await admin.addInitScript(()=>sessionStorage.setItem('busbar.admin.auth.v1',JSON.stringify({username:'import-admin',authHeader:`Basic ${btoa('import-admin:import-password')}`})));
  await admin.goto(`${base}/admin.html`);
  await admin.locator('#adminPriceCatalogCard').waitFor({state:'visible'});
  await admin.locator('#adminPriceCatalogFile').setInputFiles({name:'prices.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:file});
  const previewResponse = admin.waitForResponse(response=>response.url().includes('/api/admin/price-catalog/preview'));
  await admin.locator('#adminPriceCatalogPreview').click();
  await admin.locator('#adminPriceCatalogImport:enabled').waitFor();
  const preview = await (await previewResponse).json();
  assert.equal(await admin.locator('#adminPriceCatalogReady').isVisible(), true);
  assert.match(await admin.locator('#adminPriceCatalogStatus').textContent(), /lest og kontrollert.*Klar til aktivering/);
  assert.equal(await admin.locator('#adminPriceCatalogStatus').evaluate(el=>el.classList.contains('is-success')), true);
  const sortableChanges = preview.changes.map(change=>({...change,
    changePercent: change.previousPrice > 0 ? (change.nextPrice / change.previousPrice - 1) * 100 : null
  }));
  for (const key of ['code','description','system','previousPrice','nextPrice','changePercent']){
    const textColumn = ['code','description','system'].includes(key);
    const compare = (left, right)=>textColumn
      ? left[key].localeCompare(right[key], 'no', {sensitivity:'base',numeric:true})
      : Number(left[key]) - Number(right[key]);
    const button = admin.locator(`[data-table="priceCatalog"][data-key="${key}"]`);
    for (const [direction, multiplier] of [['ascending',1],['descending',-1]]){
      await button.click();
      assert.equal(await button.evaluate(el=>el.closest('th').getAttribute('aria-sort')), direction);
      const expected = [...sortableChanges].sort((left,right)=>compare(left,right)*multiplier).map(change=>change.code);
      assert.deepEqual(await admin.locator('#adminPriceCatalogChanges tr td:first-child').allTextContents(), expected,
        `${key} sorts ${direction} using raw values`);
    }
  }
  assert.equal((await fetch(`${base}/api/price-catalog`,{headers:{Authorization:`Bearer ${token}`}}).then(res=>res.json())).active,false);
  admin.on('dialog',dialog=>dialog.accept());
  await admin.locator('#adminPriceCatalogImport').click();
  await admin.locator('#adminPriceCatalogStatus').getByText(/prisendringer aktivert/).waitFor();
  assert.equal(await admin.locator('#adminPriceCatalogReady').isVisible(), false);
  await admin.locator('#adminPriceCatalogFile').setInputFiles({name:'prices.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:file});
  await admin.locator('#adminPriceCatalogPreview').click();
  await admin.locator('#adminPriceCatalogStatus').getByText('Ingen prisendringer funnet.').waitFor();
  assert.equal(await admin.locator('#adminPriceCatalogReady').isVisible(), false);
  assert.equal(await admin.locator('#adminPriceCatalogImport').isDisabled(), true);
  const current = await fetch(`${base}/api/price-catalog`,{headers:{Authorization:`Bearer ${token}`}}).then(res=>res.json());
  assert.equal(current.active,true);
  assert.equal(current.sourceFilename,'prices.xlsx');
  assert.equal((await readdir(join(directory,'price-catalog-history'))).length,1);
  await page.route('**/data/busbar*.csv',route=>route.abort());
  await setup();
  for(const config of configurations){
    await page.locator('#ampSelect').selectOption(config.amp); await page.locator('#ledere').selectOption(config.ledere);
    const rows=await calculate();
    assert.deepEqual(rows.map(cells=>cells.slice(0,6)),quantities.get(`${config.amp}/${config.ledere}`),`All quantities remain unchanged for ${config.amp} ${config.ledere}`);
    for(const row of rows)assert.equal(Number(row[6]),products.get(row[0]).rcp,'BOM uses the supplier unit price without old multipliers');
  }
  const saved = JSON.parse(await readFile(join(directory,'project-archive.json'),'utf8'));
  assert.equal(saved.users[email].projects[0].lines.length,0,'Import must not recalculate or save project lines');
});
