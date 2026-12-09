const fs = require('fs/promises');
const path = require('path');
const crypto = require('crypto');
const AdmZip = require('adm-zip');
const { XMLParser, XMLValidator } = require('fast-xml-parser');

const SOURCE_NAMES = [
  'busbar-webapp-embedded-v2.csv',
  'busbar-webapp-embedded-v2.1.csv',
  'busbar-webapp-embedded-v2.2.csv'
];
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const array = value => value === undefined ? [] : Array.isArray(value) ? value : [value];
const codeKey = value => String(value || '').trim().toUpperCase().replace(/^ZU-/, '');

function fail(message, statusCode = 400){
  const error = new Error(message);
  error.statusCode = statusCode;
  throw error;
}

function parseCsv(text){
  const delimiter = text.split(/\r?\n/, 1)[0].includes(';') ? ';' : ',';
  const rows = [];
  let row = [], cell = '', quoted = false;
  for (let i = 0; i < text.length; i++){
    const char = text[i];
    if (char === '"'){
      if (quoted && text[i + 1] === '"'){ cell += '"'; i++; }
      else quoted = !quoted;
    } else if (!quoted && char === delimiter){
      row.push(cell); cell = '';
    } else if (!quoted && (char === '\n' || char === '\r')){
      if (char === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += char;
  }
  if (quoted) fail('Ugyldig CSV i eksisterende priskatalog.', 500);
  if (cell || row.length){ row.push(cell); rows.push(row); }
  return { rows, delimiter };
}

function serializeCsv(rows, delimiter){
  const escape = value => /["\r\n,;]/.test(value)
    ? `"${value.replace(/"/g, '""')}"` : value;
  return rows.map(row => row.map(escape).join(delimiter)).join('\r\n') + '\r\n';
}

function parseSupplierWorkbook(buffer){
  if (!Buffer.isBuffer(buffer) || !buffer.length || buffer.length > MAX_UPLOAD_BYTES){
    fail('Velg en Excel-fil (.xlsx) p\u00e5 maksimalt 10 MB.');
  }
  let zip;
  try { zip = new AdmZip(buffer); }
  catch { fail('Filen er ikke en gyldig Excel-fil (.xlsx).'); }
  const entries = zip.getEntries();
  if (entries.length > 1000 || entries.reduce((sum, entry) => sum + entry.header.size, 0) > 100 * 1024 * 1024){
    fail('Excel-filen inneholder for mye utpakket data.');
  }
  if (entries.some(entry => /vbaProject\.bin$/i.test(entry.entryName))){
    fail('Makroer er ikke tillatt i prisfilen.');
  }
  const parser = new XMLParser({
    ignoreAttributes: false, attributeNamePrefix: '@', parseTagValue: false,
    processEntities: false
  });
  const xml = name => {
    const entry = zip.getEntry(name);
    if (!entry || entry.header.size > 64 * 1024 * 1024) fail(`Mangler eller ugyldig Excel-del: ${name}`);
    const data = zip.readAsText(entry);
    if (/<!DOCTYPE|<!ENTITY/i.test(data) || XMLValidator.validate(data) !== true){
      fail('Excel-filen inneholder ugyldig XML.');
    }
    return parser.parse(data);
  };
  const plainText = value => typeof value === 'string' ? value
    : value?.t !== undefined ? plainText(value.t)
    : value?.['#text'] !== undefined ? plainText(value['#text'])
    : value?.r !== undefined ? array(value.r).map(plainText).join('') : '';
  const shared = zip.getEntry('xl/sharedStrings.xml')
    ? array(xml('xl/sharedStrings.xml').sst?.si).map(plainText) : [];
  const sheets = array(xml('xl/workbook.xml').workbook?.sheets?.sheet);
  const relationships = array(xml('xl/_rels/workbook.xml.rels').Relationships?.Relationship);
  const readSheet = name => {
    const sheet = sheets.find(sheet => sheet['@name']?.toLowerCase() === name.toLowerCase());
    const relation = relationships.find(item => item['@Id'] === sheet?.['@r:id']);
    if (!relation || relation['@TargetMode'] === 'External') fail(`Excel-filen mangler arket ${name}.`);
    const target = String(relation['@Target'] || '');
    const filename = path.posix.normalize(target.startsWith('/') ? target.slice(1) : `xl/${target}`);
    if (!filename.startsWith('xl/worksheets/')) fail('Ugyldig referanse til prisarket.');
    return array(xml(filename).worksheet?.sheetData?.row).map(row => {
      const cells = {};
      for (const cell of array(row.c)){
        const column = String(cell['@r'] || '').replace(/\d+$/, '');
        const value = cell['@t'] === 's' ? shared[Number(cell.v)]
          : cell['@t'] === 'inlineStr' ? plainText(cell.is) : plainText(cell.v);
        cells[column] = { value: String(value ?? '').trim(), formula: cell.f !== undefined };
      }
      return cells;
    });
  };
  const rows = readSheet('Listino');
  const header = rows[0] || {};
  const findColumn = label => Object.keys(header).find(key => header[key].value === label);
  const reference = findColumn('Reference');
  const rcp = findColumn('RCP IP68');
  const xcp = findColumn('XCM/XCP');
  if (!reference || !rcp || !xcp) fail('Listino mangler Reference, RCP IP68 eller XCM/XCP.');
  const offer = readSheet('OFFER');
  for (const label of ['RCP IP68', 'XCM/XCP']){
    const index = offer.findIndex(row => Object.values(row).some(cell => cell.value === label));
    const column = Object.keys(offer[index] || {}).find(key => offer[index][key].value === label);
    if (!column || offer[index + 1]?.[column]?.value !== 'NOK'){
      fail(`Kan ikke bekrefte NOK som valuta for ${label}.`);
    }
  }
  const price = cell => {
    if (!cell || cell.formula || !cell.value) return null;
    const value = Number(cell.value);
    return Number.isFinite(value) && value > 0 ? Math.round(value * 10000) / 10000 : null;
  };
  const prices = new Map();
  let duplicateRows = 0;
  for (const row of rows.slice(1)){
    const code = codeKey(row[reference]?.value);
    if (!code) continue;
    const values = { rcp: price(row[rcp]), xcp: price(row[xcp]) };
    const existing = prices.get(code);
    if (existing){
      if (existing.rcp !== values.rcp || existing.xcp !== values.xcp){
        fail(`Ulike priser for samme varenummer i Excel-filen: ${code}.`);
      }
      duplicateRows++;
    } else prices.set(code, values);
  }
  if (!prices.size) fail('Ingen varenummer funnet i Listino.');
  return { prices, duplicateRows };
}

function convertPrices(files, supplier){
  const converted = {}, changes = [], missing = [];
  let matchedRows = 0, blockedRows = 0;
  for (const name of SOURCE_NAMES){
    const { rows, delimiter } = parseCsv(files[name]);
    const header = (rows[0] || []).map(value => value.trim().replace(/^\uFEFF/, ''));
    const codeIndex = header.indexOf('code'), priceIndex = header.indexOf('price');
    const descriptionIndex = header.indexOf('desc_text');
    if (codeIndex < 0 || priceIndex < 0 || descriptionIndex < 0) fail(`Ugyldig katalog: ${name}`, 500);
    const system = name === SOURCE_NAMES[2] ? 'RCP IP68' : 'XCM/XCP';
    for (const [index, row] of rows.entries()){
      if (!index || !row[codeIndex]?.trim() || !row[descriptionIndex]?.trim()) continue;
      const code = codeKey(row[codeIndex]);
      const previousPrice = Number(row[priceIndex]);
      const nextPrice = supplier.prices.get(code)?.[system === 'RCP IP68' ? 'rcp' : 'xcp'];
      if (!(nextPrice > 0)){
        const blocking = previousPrice > 0;
        if (blocking) blockedRows++;
        missing.push({ file: name, code, description: row[descriptionIndex], blocking });
        continue;
      }
      matchedRows++;
      if (previousPrice !== nextPrice){
        changes.push({ file: name, code, system, description: row[descriptionIndex], previousPrice, nextPrice });
      }
      // Preserve every non-price column, including amperage context and accessories.
      row[priceIndex] = String(nextPrice);
    }
    converted[name] = serializeCsv(rows, delimiter);
  }
  return { files: converted, changes, missing, matchedRows, blockedRows };
}

function createPriceCatalog({ sourceDir, runtimeDir }){
  const activeFile = path.join(runtimeDir, 'price-catalog.json');
  let mutation = Promise.resolve();
  async function current(){
    try {
      const state = JSON.parse(await fs.readFile(activeFile, 'utf8'));
      if (state.version !== 1 || !state.revision || !SOURCE_NAMES.every(name => typeof state.files?.[name] === 'string')){
        fail('Lagret priskatalog er ugyldig.', 500);
      }
      return state;
    } catch (error){
      if (error.code !== 'ENOENT') throw error;
    }
    const files = Object.fromEntries(await Promise.all(SOURCE_NAMES.map(async name => [name, await fs.readFile(path.join(sourceDir, name), 'utf8')])));
    const revision = crypto.createHash('sha256').update(JSON.stringify(files)).digest('hex');
    return { version: 1, revision, files, importedAt: null, sourceFilename: null };
  }
  async function preview(buffer, filename){
    if (!/\.xlsx$/i.test(filename || '')) fail('Velg en .xlsx-fil.');
    const state = await current();
    const supplier = parseSupplierWorkbook(buffer);
    const result = convertPrices(state.files, supplier);
    return {
      ...result, baseRevision: state.revision,
      digest: crypto.createHash('sha256').update(buffer).digest('hex'),
      sourceFilename: path.basename(filename), supplierProducts: supplier.prices.size,
      duplicateRows: supplier.duplicateRows,
      canImport: result.matchedRows > 0 && !result.blockedRows && result.changes.length > 0
    };
  }
  async function activate(buffer, { filename, revision, digest }){
    const run = mutation.then(async () => {
      const report = await preview(buffer, filename);
      if (revision !== report.baseRevision || digest !== report.digest){
        fail('Prisfilen eller gjeldende katalog er endret. Lag en ny forh\u00e5ndsvisning.', 409);
      }
      if (!report.canImport) fail('Importen har manglende priser eller ingen prisendringer.');
      const previous = await current();
      if (previous.revision !== report.baseRevision){
        fail('Gjeldende katalog er endret. Lag en ny forh\u00e5ndsvisning.', 409);
      }
      const importedAt = new Date().toISOString();
      const state = {
        version: 1, revision: crypto.randomUUID(), files: report.files,
        importedAt, sourceFilename: report.sourceFilename, digest: report.digest,
        changedRows: report.changes.length, matchedRows: report.matchedRows
      };
      const backupDir = path.join(runtimeDir, 'price-catalog-history');
      await fs.mkdir(backupDir, { recursive: true });
      await fs.writeFile(path.join(backupDir, `${crypto.randomUUID()}.json`), JSON.stringify(previous), { flag: 'wx' });
      const temporary = `${activeFile}.${crypto.randomUUID()}.tmp`;
      try {
        await fs.writeFile(temporary, JSON.stringify(state), { flag: 'wx' });
        await fs.rename(temporary, activeFile);
      } finally {
        await fs.rm(temporary, { force: true });
      }
      return { importedAt, sourceFilename: state.sourceFilename, revision: state.revision, changedRows: state.changedRows };
    });
    mutation = run.catch(() => {});
    return run;
  }
  return { current, preview, activate };
}

module.exports = { SOURCE_NAMES, MAX_UPLOAD_BYTES, parseCsv, parseSupplierWorkbook, convertPrices, createPriceCatalog };
