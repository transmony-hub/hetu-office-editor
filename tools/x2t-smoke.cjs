// Checks a built x2t (WebAssembly) in Node: a spreadsheet with Latin, Arabic, Hindi text and an emoji becomes a CSV in
// UTF-8, UTF-16 LE and UTF-16 BE with every character kept and the right byte order mark (patches/x2t/0001: without
// it the WebAssembly build cut each character to one byte).
// 31 Dec 2026: and a spreadsheet that keeps its texts inside the cells (inlineStr: files made by programs, Hetu's own
// templates and reports) comes through the editor's format and back with every text (patches/x2t/0002: without it, texts
// side by side in one look all became the first one).
// Usage: node tools/x2t-smoke.cjs <dir with x2t.js and x2t.wasm> <tests/fixtures/unicode.xlsx> [<tests/fixtures/inline.xlsx>]
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const dir = path.resolve(process.argv[2]);
const input = path.resolve(process.argv[3]);
const inline = process.argv[4] ? path.resolve(process.argv[4]) : null;
const INLINE = ['Category,Budget,Actual,Difference', 'Rent,,,=1+2', 'Rent,7,भोजन,last'];
const EXPECT = ['Item,Amount,Note', 'Rent,1200,إيجار', '"Food, drinks",350.5,भोजन', 'Total 😀,1550.5,'];
// x2t codepage -> byte order mark and how to read the result
const ENCODINGS = [
  { cp: 46, bom: [0xEF, 0xBB, 0xBF], read: (b) => b.toString('utf8') },
  { cp: 48, bom: [0xFF, 0xFE], read: (b) => b.toString('utf16le') },
  { cp: 49, bom: [0xFE, 0xFF], read: (b) => Buffer.from(b.subarray(0, b.length - (b.length % 2))).swap16().toString('utf16le') }
];

const timer = setTimeout(() => { console.error('x2t did not start'); process.exit(1); }, 120000);
global.Module = {
  onRuntimeInitialized() {
    clearTimeout(timer);
    const FS = global.Module.FS;
    ['/working', '/working/media', '/working/fonts', '/working/themes'].forEach((p) => { try { FS.mkdir(p); } catch (e) { /* there */ } });
    FS.writeFile('/working/in.xlsx', fs.readFileSync(input));
    let bad = 0;
    for (const enc of ENCODINGS) {
      FS.writeFile('/working/params.xml', '<?xml version="1.0" encoding="utf-8"?>' +
        '<TaskQueueDataConvert xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema">' +
        '<m_sFileFrom>/working/in.xlsx</m_sFileFrom><m_sThemeDir>/working/themes</m_sThemeDir>' +
        '<m_sFileTo>/working/out.csv</m_sFileTo><m_nFormatTo>260</m_nFormatTo>' +
        '<m_nCsvTxtEncoding>' + enc.cp + '</m_nCsvTxtEncoding><m_nCsvDelimiter>4</m_nCsvDelimiter>' +
        '<m_bIsNoBase64>false</m_bIsNoBase64></TaskQueueDataConvert>');
      const code = global.Module.ccall('main1', 'number', ['string'], ['/working/params.xml']);
      let out;
      try { out = Buffer.from(FS.readFile('/working/out.csv')); FS.unlink('/working/out.csv'); } catch (e) { out = null; }
      if (!out) { console.error('codepage ' + enc.cp + ': no CSV (x2t code ' + code + ')'); bad++; continue; }
      const bomOk = enc.bom.every((v, i) => out[i] === v);
      const text = enc.read(out.subarray(enc.bom.length));
      const missing = EXPECT.filter((line) => !text.split(/\r?\n/).includes(line));
      console.log('codepage ' + enc.cp + ':\n' + text);
      if (!bomOk) { console.error('codepage ' + enc.cp + ': wrong byte order mark'); bad++; }
      if (missing.length) { console.error('codepage ' + enc.cp + ': lines missing or damaged: ' + JSON.stringify(missing)); bad++; }
    }
    if (inline) {
      // As the editor does it: the file to the editor's own format, that back to a file; then read as text.
      const convert = (from, to, more) => {
        FS.writeFile('/working/params.xml', '<?xml version="1.0" encoding="utf-8"?><TaskQueueDataConvert><m_sFileFrom>' + from +
          '</m_sFileFrom><m_sThemeDir>/working/themes</m_sThemeDir><m_sFileTo>' + to + '</m_sFileTo>' + (more || '') +
          '<m_bIsNoBase64>false</m_bIsNoBase64></TaskQueueDataConvert>');
        global.Module.ccall('main1', 'number', ['string'], ['/working/params.xml']);
        return Buffer.from(FS.readFile(to));
      };
      FS.writeFile('/working/inline.xlsx', fs.readFileSync(inline));
      convert('/working/inline.xlsx', '/working/Editor.bin');
      convert('/working/Editor.bin', '/working/back.xlsx');
      const text = convert('/working/back.xlsx', '/working/back.csv', '<m_nFormatTo>260</m_nFormatTo>' +
        '<m_nCsvTxtEncoding>46</m_nCsvTxtEncoding><m_nCsvDelimiter>4</m_nCsvDelimiter>').toString('utf8').replace(/^\uFEFF/, '');
      const lines = text.split(/\r?\n/).filter(Boolean).map((l) => l.replace(/,+$/, ''));
      console.log('texts inside the cells:\n' + text);
      if (JSON.stringify(lines) !== JSON.stringify(INLINE)) { console.error('texts inside the cells: wrong, wanted ' + JSON.stringify(INLINE)); bad++; }
    }
    if (bad) process.exit(1);
    console.log('x2t CSV: UTF-8 and UTF-16 kept (Latin, Arabic, Hindi, emoji)');
    process.exit(0);
  }
};
global.require = require;
global.__dirname = dir;
global.__filename = path.join(dir, 'x2t.js');
vm.runInThisContext(fs.readFileSync(path.join(dir, 'x2t.js'), 'utf8'), { filename: path.join(dir, 'x2t.js') });
