const fs = require('fs/promises');
const path = require('path');
const crypto = require('crypto');
const { StringDecoder } = require('string_decoder');
const AdmZip = require('adm-zip');
const sax = require('sax');

const SOURCE_NAMES = [
  'busbar-webapp-embedded-v2.csv',
  'busbar-webapp-embedded-v2.1.csv',
  'busbar-webapp-embedded-v2.2.csv'
];
const MAX_UPLOAD_BYTES = 10 * 1024 * 1024;
const codeKey = value => String(value || '').trim().toUpperCase().replace(/^ZU-/, '');
const localName = name => name.slice(name.lastIndexOf(':') + 1);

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
  const readXml = (name, { open, close, text } = {}) => {
    const entry = zip.getEntry(name);
    if (!entry || entry.header.size > 64 * 1024 * 1024) fail(`Mangler eller ugyldig Excel-del: ${name}`);
    const parser = sax.parser(true, { strictEntities: true, position: false });
    let depth = 0;
    parser.onerror = () => fail('Excel-filen inneholder ugyldig XML.');
    parser.ondoctype = () => fail('Excel-filen inneholder ugyldig XML.');
    parser.onopentag = tag => {
      if (++depth > 64) fail('Excel-filen inneholder for mange nestede XML-elementer.');
      open?.(localName(tag.name), tag.attributes);
    };
    parser.onclosetag = name => { close?.(localName(name)); depth--; };
    parser.ontext = parser.oncdata = value => text?.(value);
    // Keep decompressed XML outside the JS heap; never build a whole worksheet tree.
    const data = entry.getData();
    const decoder = new StringDecoder('utf8');
    for (let offset = 0; offset < data.length; offset += 64 * 1024){
      parser.write(decoder.write(data.subarray(offset, offset + 64 * 1024)));
    }
    parser.write(decoder.end()).close();
  };
  const appendText = (current, value) => {
    if (current.length + value.length > 64 * 1024) fail('Excel-filen inneholder for lang celletekst.');
    return current + value;
  };
  const shared = [];
  if (zip.getEntry('xl/sharedStrings.xml')){
    let value = null, readingText = false, phonetic = false;
    readXml('xl/sharedStrings.xml', {
      open(name){
        if (name === 'si') value = '';
        if (name === 'rPh') phonetic = true;
        if (name === 't' && !phonetic) readingText = true;
      },
      text(text){ if (value !== null && readingText) value = appendText(value, text); },
      close(name){
        if (name === 't') readingText = false;
        if (name === 'rPh') phonetic = false;
        if (name === 'si'){ shared.push(value); value = null; }
      }
    });
  }
  const sheets = [], relationships = [];
  readXml('xl/workbook.xml', { open(name, attributes){ if (name === 'sheet') sheets.push(attributes); } });
  readXml('xl/_rels/workbook.xml.rels', { open(name, attributes){ if (name === 'Relationship') relationships.push(attributes); } });
  const readSheet = (name, onRow) => {
    const sheet = sheets.find(sheet => sheet.name?.toLowerCase() === name.toLowerCase());
    const relation = relationships.find(item => item.Id === sheet?.['r:id']);
    if (!relation || relation.TargetMode === 'External') fail(`Excel-filen mangler arket ${name}.`);
    const target = String(relation.Target || '');
    const filename = path.posix.normalize(target.startsWith('/') ? target.slice(1) : `xl/${target}`);
    if (!filename.startsWith('xl/worksheets/')) fail('Ugyldig referanse til prisarket.');
    let row = null, cell = null, column = '', type = '', readingText = false, phonetic = false;
    readXml(filename, {
      open(name, attributes){
        if (name === 'row') row = {};
        if (name === 'c' && row){
          cell = { value: '', formula: false };
          column = String(attributes.r || '').replace(/\d+$/, '');
          type = attributes.t;
        }
        if (!cell) return;
        if (name === 'f') cell.formula = true;
        if (name === 'rPh') phonetic = true;
        if (name === 'v' || (name === 't' && type === 'inlineStr' && !phonetic)) readingText = true;
      },
      text(value){ if (cell && readingText) cell.value = appendText(cell.value, value); },
      close(name){
        if (name === 'v' || name === 't') readingText = false;
        if (name === 'rPh') phonetic = false;
        if (name === 'c' && cell){
          if (type === 's') cell.value = cell.value.trim() ? shared[Number(cell.value)] ?? '' : '';
          cell.value = cell.value.trim();
          row[column] = cell;
          cell = null;
        }
        if (name === 'row' && row){ onRow(row); row = null; }
      }
    });
  };
  const currencyLabels = ['RCP IP68', 'XCM/XCP'];
  const confirmedCurrencies = new Set();
  let previousOfferRow = {};
  readSheet('OFFER', row => {
    for (const label of currencyLabels){
      if (confirmedCurrencies.has(label)) continue;
      const column = Object.keys(previousOfferRow).find(key => previousOfferRow[key].value === label);
      if (!column) continue;
      if (row[column]?.value !== 'NOK') fail(`Kan ikke bekrefte NOK som valuta for ${label}.`);
      confirmedCurrencies.add(label);
    }
    previousOfferRow = row;
  });
  for (const label of currencyLabels){
    if (!confirmedCurrencies.has(label)) fail(`Kan ikke bekrefte NOK som valuta for ${label}.`);
  }
  const price = cell => {
    if (!cell || cell.formula || !cell.value) return null;
    const value = Number(cell.value);
    return Number.isFinite(value) && value > 0 ? Math.round(value * 10000) / 10000 : null;
  };
  const prices = new Map();
  let duplicateRows = 0;
  let reference, rcp, xcp;
  readSheet('Listino', row => {
    if (!reference){
      const findColumn = label => Object.keys(row).find(key => row[key].value === label);
      reference = findColumn('Reference');
      rcp = findColumn('RCP IP68');
      xcp = findColumn('XCM/XCP');
      if (!reference || !rcp || !xcp) fail('Listino mangler Reference, RCP IP68 eller XCM/XCP.');
      return;
    }
    const code = codeKey(row[reference]?.value);
    if (!code) return;
    const values = { rcp: price(row[rcp]), xcp: price(row[xcp]) };
    const existing = prices.get(code);
    if (existing){
      if (existing.rcp !== values.rcp || existing.xcp !== values.xcp){
        fail(`Ulike priser for samme varenummer i Excel-filen: ${code}.`);
      }
      duplicateRows++;
    } else prices.set(code, values);
  });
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
