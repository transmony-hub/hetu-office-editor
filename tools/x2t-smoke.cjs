// Checks a built x2t (WebAssembly) in Node: a spreadsheet with Latin, Arabic and Hindi text becomes a UTF-8 CSV
// with every character kept (patches/x2t/0001: without it the WebAssembly build cut each character to one byte).
// Usage: node tools/x2t-smoke.cjs <dir with x2t.js and x2t.wasm> <tests/fixtures/unicode.xlsx>
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const dir = path.resolve(process.argv[2]);
const input = path.resolve(process.argv[3]);
const EXPECT = ['Item,Amount,Note', 'Rent,1200,إيجار', '"Food, drinks",350.5,भोजन'];

const timer = setTimeout(() => { console.error('x2t did not start'); process.exit(1); }, 120000);
global.Module = {
  onRuntimeInitialized() {
    clearTimeout(timer);
    const FS = global.Module.FS;
    ['/working', '/working/media', '/working/fonts', '/working/themes'].forEach((p) => { try { FS.mkdir(p); } catch (e) { /* there */ } });
    FS.writeFile('/working/in.xlsx', fs.readFileSync(input));
    FS.writeFile('/working/params.xml', '<?xml version="1.0" encoding="utf-8"?>' +
      '<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema">' +
      '<m_sFileFrom>/working/in.xlsx</m_sFileFrom><m_sThemeDir>/working/themes</m_sThemeDir>' +
      '<m_sFileTo>/working/out.csv</m_sFileTo><m_nFormatTo>260</m_nFormatTo>' +
      '<m_nCsvTxtEncoding>46</m_nCsvTxtEncoding><m_nCsvDelimiter>4</m_nCsvDelimiter>' +
      '<m_bIsNoBase64>false</m_bIsNoBase64></TaskQueueDataConvert>');
    const code = global.Module.ccall('main1', 'number', ['string'], ['/working/params.xml']);
    let out;
    try { out = Buffer.from(FS.readFile('/working/out.csv')); } catch (e) { out = null; }
    if (!out) { console.error('no CSV (x2t code ' + code + ')'); process.exit(1); }
    const text = out.toString('utf8').replace(/^﻿/, '');
    console.log(text);
    const missing = EXPECT.filter((line) => !text.split(/\r?\n/).includes(line));
    if (missing.length) { console.error('CSV lines missing or damaged: ' + JSON.stringify(missing)); process.exit(1); }
    console.log('x2t CSV: UTF-8 kept (Latin, Arabic, Hindi)');
    process.exit(0);
  }
};
global.require = require;
global.__dirname = dir;
global.__filename = path.join(dir, 'x2t.js');
vm.runInThisContext(fs.readFileSync(path.join(dir, 'x2t.js'), 'utf8'), { filename: path.join(dir, 'x2t.js') });
