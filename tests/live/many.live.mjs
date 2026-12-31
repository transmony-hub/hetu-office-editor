// 31 Dec 2026 (OF-60): three and four people at once, long files, tables and pictures, a line that is gone for a minute, saving
// while the others write, taking back. Real browser pages, the real editor. How to run: kit.mjs (MADE = the folder of make-files.py).
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { kit, suite, Relay, Person, until, file, words, alike, allAlike, quiet, cell } from './kit.mjs';

const k = await kit();
const { t, two, group, end, unzip } = suite(k);
const FOUR = [30, 60, 110, 180]; // ms, each at another speed
// Puts the cursor behind the first place where these words are (a document), as a click there would.
const behind = async (p, what, mark = false) => {
  await p.page.mouse.click(660, 420); // the editor has the keyboard
  const n = await p.inner.evaluate(([w]) => { const r = window.editor.getJsApi().GetDocument().Search(w, true); if (r[0]) r[0].Select(); return r.length; }, [what]);
  assert.ok(n > 0, `${p.name} finds ${what}`); if (!mark) await p.page.keyboard.press('ArrowRight'); await p.page.waitForTimeout(80);
};
// Puts the cursor at the end of the text box of a slide (made by make-files.py: always at the same place), by a click.
const onSlide = async (p, slide) => { await p.inner.evaluate((n) => window.editor.goToPage(n), slide); await p.page.waitForTimeout(500); await p.page.mouse.click(420, 335); await p.page.waitForTimeout(250); await p.page.keyboard.press('End'); };
const type = (p, text, delay = 45) => p.page.keyboard.type(text, { delay });
const doc = (s) => words(unzip(s.bytes, 'word/document.xml'));
const pdfText = (b) => execFileSync('pdftotext', ['-', '-'], { input: b, encoding: 'utf8' });
const plain = (xml) => xml.replace(/ w14:paraId="[^"]*"| w14:textId="[^"]*"| w:rsid\w*="[^"]*"/g, '');
const fine = async (list) => { for (const p of list) assert.equal(await p.page.evaluate(() => got.filter((g) => /liveFailed|error/.test(g.type)).map((g) => g.type + ' ' + g.reason).join()), '', `${p.name} was not stopped`); };
const val = (p, r) => p.inner.evaluate((x) => window.Asc.editor.getJsApi().GetActiveSheet().GetRange(x).GetText(), r);

// ---- three and four people ----
await t('docs, 4 people: everybody writes in another paragraph at once, then all in the same one; every word is there, 4 saves are the same', async () => {
  const { all, relay } = await group('letter.docx', 'mixed.docx', FOUR);
  await Promise.all(['Opening words.', 'Under the first picture.', 'Between table and picture.', 'Closing words.'].map(async (w, i) => { await behind(all[i], w); await type(all[i], ` ${all[i].name} writes one two three.`); }));
  await allAlike(all, all.map((p) => ` ${p.name} writes one two three.`));
  for (const p of all) await behind(p, 'Opening words.');
  await all[1].page.keyboard.press('End'); await all[2].page.keyboard.press('Home');
  await Promise.all([type(all[0], ' AAAA aaaa', 70), type(all[1], ' BBBB bbbb', 55), type(all[2], 'CCCC cccc ', 60)]);
  await allAlike(all, [' AAAA aaaa', ' BBBB bbbb', 'CCCC cccc ']); await quiet(relay); await fine(all);
  const xml = []; for (const p of all) xml.push(plain(unzip((await p.save()).bytes, 'word/document.xml'))); for (const x of xml) assert.equal(x, xml[0]);
  assert.equal((xml[0].match(/<pic:pic/g) || []).length, 2, 'both pictures are there');
});
await t('sheets, 4 people: 40 cells at once in four columns, one sum over all of them', async () => {
  const { all, relay } = await group('s.xlsx', 'blank.xlsx', FOUR); await all[0].page.waitForTimeout(800);
  for (const p of all) await p.page.mouse.click(400, 400);
  // Slowly and with a pause: the editor's list of formula names (after the "D") comes a moment later, and an Enter that comes
  // before it chooses from it. Seen with a computer six times slower also for one person alone: the editor's own behaviour.
  await all[3].inner.evaluate(() => window.Asc.editor.asc_findCell('F1')); await type(all[3], '=SUM(A1:D10)', 90); await all[3].page.waitForTimeout(600); await all[3].page.keyboard.press('Enter'); await all[3].page.waitForTimeout(600);
  await Promise.all(all.map(async (p, i) => { for (let r = 1; r <= 10; r++) await cell(p, 'ABCD'[i] + r, String((i + 1) * r)); }));
  await allAlike(all); await quiet(relay); await fine(all);
  for (const p of all) assert.equal(await val(p, 'F1'), '550', await p.text());
  assert.match(unzip((await all[2].save()).bytes, 'xl/worksheets/sheet1.xml'), /<v>550<\/v>/);
});
await t('slides, 3 people: text on three slides at once, one adds a slide, one takes a slide out', async () => {
  const { all, relay } = await group('talk.pptx', 'mixed.pptx', FOUR.slice(0, 3)); await all[0].page.waitForTimeout(800);
  await Promise.all(all.map(async (p, i) => { await onSlide(p, i); await type(p, ` by ${p.name}`, 50); }));
  await allAlike(all, all.map((p) => `by ${p.name}`)); await quiet(relay);
  await all[2].inner.evaluate(() => window.editor.goToPage(3)); await all[2].page.waitForTimeout(400);
  await Promise.all([all[0].inner.evaluate(() => window.editor.AddSlide()), all[2].inner.evaluate(() => window.editor.DeleteSlide())]);
  const count = (p) => p.inner.evaluate(() => window.editor.getJsApi().GetPresentation().GetSlidesCount());
  await until('4 slides at everybody', async () => (await Promise.all(all.map(count))).every((n) => n === 4)); await allAlike(all); await fine(all);
  const s = unzip((await all[1].save()).bytes, 'ppt/slides/slide*.xml'); for (const p of all) assert.ok(s.includes(`by ${p.name}`)); assert.ok(!s.includes('Text of slide 4'));
});

// ---- the same word, the same cell ----
await t('docs: two mark the same word and write another one over it at the same moment: both end the same, the old word is gone', async () => {
  const { a, b, relay } = await two('m.docx', 'mixed.docx');
  for (const p of [a, b]) await behind(p, 'Closing', true);
  await Promise.all([type(a, 'Final'), type(b, 'Last')]); await quiet(relay);
  const x = await alike(a, b, ' words.'); const line = JSON.parse(x)[1].at(-1).t; assert.ok(!line.includes('Closing'), line);
  for (const c of 'FinalLast') assert.ok(line.includes(c), line); await fine([a, b]);
  assert.equal(doc(await a.save()), doc(await b.save()));
});
await t('sheets, 3 people: the same cell again and again as people type: always one of the values, the same on every screen', async () => {
  const { all, relay } = await group('s.xlsx', 'blank.xlsx', FOUR.slice(0, 3)); await all[0].page.waitForTimeout(800);
  for (const p of all) await p.page.mouse.click(400, 400);
  for (let i = 0; i < 3; i++) {
    await Promise.all(all.map(async (p, n) => { await p.inner.evaluate((r) => window.Asc.editor.asc_findCell(r), `B${i + 2}`); await p.page.waitForTimeout(150); await type(p, `${n + 1}${n + 1}${n + 1}`, 250); await p.page.keyboard.press('Enter'); }));
    await quiet(relay); await fine(all); const x = await allAlike(all, [`B${i + 2}`]); assert.match(JSON.parse(x)[1].at(-1).v, /^(111|222|333)$/);
  }
  // One after the other the same cell can be changed by everybody.
  for (const p of all) { await cell(p, 'B2', p.name); await allAlike(all, [`"${p.name}"`]); }
});

await t('sheets, 3 people: numbers typed quickly one under the other (number, Enter, number, Enter): no key is lost, also on a slow line', async () => {
  const { all, relay } = await group('s.xlsx', 'blank.xlsx', [60, 150, 250]); await all[0].page.waitForTimeout(800);
  for (const p of all) await p.page.mouse.click(400, 400);
  const N = 25; const col = 'ACE'; const want = (i, r) => String((i + 2) * r + 3);
  for (const [i, p] of all.entries()) await p.inner.evaluate((r) => window.Asc.editor.asc_findCell(r), `${col[i]}1`);
  await Promise.all(all.map(async (p, i) => { for (let r = 1; r <= N; r++) { await type(p, want(i, r), [70, 90, 110][i]); await p.page.keyboard.press('Enter'); await p.page.waitForTimeout([70, 90, 110][i]); } }));
  await quiet(relay); await fine(all); const x = JSON.parse(await allAlike(all))[1]; const at = Object.fromEntries(x.map((c) => [c.a, c.v]));
  for (const [i] of all.entries()) assert.deepEqual(Array.from({ length: N }, (_, r) => at[col[i] + (r + 1)]), Array.from({ length: N }, (_, r) => want(i, r + 1)), `column ${col[i]}`);
});

// ---- tables and pictures ----
await t('docs: one writes in a table while the other puts a row in, takes one out and takes the picture away', async () => {
  const { a, b, relay } = await two('m.docx', 'mixed.docx');
  await behind(a, 'R3C2'); await behind(b, 'R2C1');
  await Promise.all([type(a, ' written by Anna in the table'), (async () => { await b.inner.evaluate(() => window.editor.addRowBelow(1)); await b.page.waitForTimeout(400); await behind(b, 'R5C1'); await b.inner.evaluate(() => window.editor.remRow()); })()]);
  await alike(a, b, 'R3C2 written by Anna in the table'); await quiet(relay);
  await Promise.all([behind(a, 'S21').then(() => type(a, ' again')), b.inner.evaluate(() => { window.editor.getJsApi().GetDocument().GetAllDrawingObjects()[0].Select(); window.editor.asc_Remove(); })]);
  await alike(a, b, 'S21 again'); await quiet(relay); await fine([a, b]); await alike(a, b);
  const x = plain(unzip((await a.save()).bytes, 'word/document.xml')); assert.equal(x, plain(unzip((await b.save()).bytes, 'word/document.xml')));
  assert.equal((x.match(/<w:tr[ >]/g) || []).length, 8, 'five rows, one more, one less, and three'); assert.ok(!x.includes('R5C1')); assert.equal((x.match(/<pic:pic/g) || []).length, 1);
});
await t('docs: one takes out the table in which the other is writing: both end the same', async () => {
  const { a, b, relay } = await two('m.docx', 'mixed.docx'); await behind(a, 'S11'); await behind(b, 'S12');
  await Promise.all([type(a, ' and more and more', 60), (async () => { await b.page.waitForTimeout(300); await b.inner.evaluate(() => window.editor.remTable()); })()]);
  await quiet(relay); await alike(a, b, 'Closing words.'); await fine([a, b]); assert.equal(plain(unzip((await a.save()).bytes, 'word/document.xml')), plain(unzip((await b.save()).bytes, 'word/document.xml')));
});
await t('sheets: one sorts, puts in a column and a sheet, the other goes on writing beside it and on the second sheet', async () => {
  const { a, b, relay } = await two('m.xlsx', 'mixed.xlsx'); await a.page.waitForTimeout(800); for (const p of [a, b]) await p.page.mouse.click(400, 600);
  const api = (p, fn, ...x) => p.inner.evaluate(([f, z]) => window[f](...z), [fn, x]);
  for (const p of [a, b]) await p.inner.evaluate(() => { window.tt = { sort: (r) => { Asc.editor.asc_findCell(r); Asc.editor.asc_sortColFilter(Asc.c_oAscSortOptions.Ascending, undefined, undefined, undefined, true); }, col: (r) => { Asc.editor.asc_findCell(r); Asc.editor.asc_insertCells(Asc.c_oAscInsertOptions.InsertColumns); } }; });
  await Promise.all([a.inner.evaluate(() => window.tt.sort('A2:D11')), cell(b, 'F20', 'beside')]); await alike(a, b, 'beside'); await quiet(relay);
  await Promise.all([a.inner.evaluate(() => window.tt.col('A1')), cell(b, 'F21', 'later')]); await alike(a, b, 'later'); await quiet(relay); await fine([a, b]);
  for (const p of [a, b]) await until('the sum moved along', async () => (await val(p, 'E12')) === '650');
  await Promise.all([a.inner.evaluate(() => Asc.editor.asc_addWorksheet('Third')), b.inner.evaluate(() => Asc.editor.asc_showWorksheet(1))]); await b.page.waitForTimeout(500); await cell(b, 'C3', '=Stock!E12+1');
  const names = (p) => p.inner.evaluate(() => Asc.editor.getJsApi().GetSheets().map((s) => s.GetName() + ':' + s.GetRange('C3').GetText()).join()); await quiet(relay);
  await until('the same sheets', async () => (await names(a)) === (await names(b)) && (await names(a)).includes('Third') && (await names(a)).includes('Second:651')); await fine([a, b]);
  const f = await a.save(); assert.match(unzip(f.bytes, 'xl/workbook.xml'), /name="Third"/); assert.match(unzip(f.bytes, 'xl/worksheets/sheet*.xml'), /<f[^>]*>Stock!E12\+1<\/f>/);
  void api;
});

// ---- taking back ----
await t('docs: Ctrl+Z takes back my own words, never the other person\'s', async () => {
  const { a, b, relay } = await two('m.docx', 'mixed.docx'); await behind(a, 'Opening words.'); await behind(b, 'Closing words.');
  await Promise.all([type(a, ' From Anna'), type(b, ' From Ben')]); await alike(a, b, ' From Anna', ' From Ben'); await quiet(relay);
  for (let i = 0; i < 14 && (await a.text()).includes('words. F'); i++) { await a.page.keyboard.press('Control+z'); await a.page.waitForTimeout(150); }
  await quiet(relay); const x = await alike(a, b, ' From Ben', 'Opening words.'); assert.ok(!x.includes('Anna'), 'Anna\'s words are gone at both'); 
  // Ctrl+Y: the editor has no "again" while several people write (ONLYOFFICE's fast mode); it must do no harm.
  for (let i = 0; i < 3; i++) await a.page.keyboard.press('Control+y'); await quiet(relay); await alike(a, b, ' From Ben', 'Opening words.'); await fine([a, b]);
});
await t('sheets: Ctrl+Z takes back my own cells, never the other person\'s', async () => {
  const { a, b, relay } = await two('s.xlsx', 'blank.xlsx'); await a.page.waitForTimeout(800); for (const p of [a, b]) await p.page.mouse.click(400, 400);
  await Promise.all([cell(a, 'A1', 'anna1'), cell(b, 'B1', 'ben1')]); await Promise.all([cell(a, 'A2', 'anna2'), cell(b, 'B2', 'ben2')]); await alike(a, b, 'anna2', 'ben2'); await quiet(relay);
  for (let i = 0; i < 4; i++) { await a.page.keyboard.press('Control+z'); await a.page.waitForTimeout(250); }
  await quiet(relay); const x = await alike(a, b, 'ben1', 'ben2'); assert.ok(!x.includes('anna'), x); await fine([a, b]);
});
await t('slides: Ctrl+Z takes back my own words, never the other person\'s', async () => {
  const { a, b, relay } = await two('talk.pptx', 'mixed.pptx'); await a.page.waitForTimeout(800);
  await onSlide(a, 0); await onSlide(b, 1); await Promise.all([type(a, ' ANNA'), type(b, ' BENBEN')]); await alike(a, b, 'ANNA', 'BENBEN'); await quiet(relay);
  for (let i = 0; i < 8 && (await a.text()).includes(' A'); i++) { await a.page.keyboard.press('Control+z'); await a.page.waitForTimeout(200); }
  await quiet(relay); const x = await alike(a, b, 'BENBEN'); assert.ok(!x.includes('ANNA'), x.slice(0, 300)); await fine([a, b]);
});

// ---- saving while the others write ----
for (const [name, from, inner, start] of [['m.docx', 'mixed.docx', 'word/document.xml'], ['s.xlsx', 'blank.xlsx', 'xl/worksheets/sheet1.xml'], ['talk.pptx', 'mixed.pptx', 'ppt/slides/slide*.xml']]) {
  await t(`${name}: Ben saves five times while Anna writes without a stop: every save works, holds a real moment, and says the right number`, async () => {
    void start; const { a, b, relay } = await two(name, from); await a.page.waitForTimeout(800); let done = false; let n = 0;
    if (name === 'm.docx') await behind(a, 'Opening words.'); else if (name === 's.xlsx') for (const p of [a, b]) await p.page.mouse.click(400, 400); else await onSlide(a, 0);
    const writing = (async () => { while (!done) { n++; if (name === 's.xlsx') await cell(a, `A${n}`, `w${n}w`); else await type(a, ` w${n}w`, 60); } })();
    const held = []; let last = 0;
    try { for (let i = 0; i < 5; i++) { await b.page.waitForTimeout(900); const before = Date.now(); const s = await b.save(); held.push(Date.now() - before); assert.ok(Number(s.seq) > last, 'a later number each time'); last = Number(s.seq);
      const xml = name === 's.xlsx' ? unzip(s.bytes, 'xl/sharedStrings.xml') : unzip(s.bytes, inner); const all = [...xml.replace(/<[^>]+>/g, '').matchAll(/w(\d+)w/g)].map((m) => Number(m[1])); assert.ok(all.length > 0); assert.deepEqual([...all].sort((x, y) => x - y), all.map((_, j) => j + 1), 'no word is missing in the middle'); } } finally { done = true; await writing; }
    console.log(`   a save took ${held.join(', ')} ms while the other wrote`); await quiet(relay); await alike(a, b, `w${n}w`); await fine([a, b]);
    const s = await b.save(); await a.tell('liveSaved', { seq: s.seq }); await b.tell('liveSaved', { seq: s.seq }); await until('nothing unsaved at both', async () => !(await a.dirty()) && !(await b.dirty()));
  });
}

// ---- a line that is gone for a minute ----
await t('docs: Ben\'s line is gone for 60 seconds while both write: afterwards everything of both is there', async () => {
  const { a, b, relay } = await two('m.docx', 'mixed.docx'); await behind(a, 'Opening words.'); await behind(b, 'Closing words.');
  let go; const gap = new Promise((ok) => { go = ok; }); b.held = gap; b.heldOut = gap;
  await Promise.all([type(a, ' Anna writes in the minute without Ben.', 300), type(b, ' Ben writes in the minute without a line.', 300)]);
  await a.page.waitForTimeout(47000); assert.ok(!(await a.text()).includes('Ben writes'));
  b.held = null; b.heldOut = null; go(); await alike(a, b, ' Anna writes in the minute without Ben.', ' Ben writes in the minute without a line.'); await quiet(relay); await fine([a, b]);
  assert.ok(doc(await b.save()).includes('Anna writes in the minute without Ben.'));
});
await t('sheets: Ben\'s line is gone for 60 seconds; other cells of both are there afterwards; the same cell: Ben is told, nothing is mixed', async () => {
  for (const same of [false, true]) {
    const { a, b, relay } = await two('s.xlsx', 'blank.xlsx'); await a.page.waitForTimeout(800); for (const p of [a, b]) await p.page.mouse.click(400, 400);
    let go; const gap = new Promise((ok) => { go = ok; }); b.held = gap; b.heldOut = gap;
    await cell(b, 'B3', 'ben'); await cell(a, same ? 'B3' : 'A3', 'anna'); await a.page.waitForTimeout(same ? 5000 : 58000); b.held = null; b.heldOut = null; go();
    if (!same) { await alike(a, b, 'ben', 'anna'); await fine([a, b]); } else {
      await until('Ben\'s page opens the file again', () => b.page.evaluate(() => got.some((g) => g.type === 'liveFailed' && g.reason === 'again'))); await b.close();
      const c = await new Person(k, relay, 'ben-2', 'Ben').open('s.xlsx', file('blank.xlsx')); await c.page.waitForTimeout(500); const x = await alike(a, c, 'anna'); assert.ok(!x.includes('"ben"')); await fine([a]);
    }
    for (const c of k.browser.contexts()) await c.close().catch(() => {});
  }
});

// ---- very long files ----
await t('docs: 6,000 paragraphs (about 250 pages): both write, one at the beginning, one at the end; who comes later has it too', async () => {
  const at = Date.now(); const { a, b, relay } = await two('long.docx', 'long.docx'); const opened = Date.now() - at;
  await behind(a, 'Chapter 1'); await behind(b, 'Paragraph 5999.');
  const w = Date.now(); await Promise.all([type(a, ' Anna at the beginning'), type(b, ' Ben at the end')]);
  await allAlike([a, b], [' Anna at the beginning', ' Ben at the end'], 60000); const seen = Date.now() - w; await fine([a, b]);
  const s0 = Date.now(); const s = await a.save(); const saved = Date.now() - s0; assert.ok(doc(s).includes(' Ben at the end')); await quiet(relay);
  const c0 = Date.now(); const c = await new Person(k, relay, 'cara-1', 'Cara').open('long.docx', file('long.docx')); await until('Cara has the same', async () => (await c.text()) === (await a.text()), 60000);
  console.log(`   two pages open in ${opened} ms, both seen after ${seen} ms, saved in ${saved} ms, the third in after ${Date.now() - c0} ms`);
});
await t('sheets: 20,000 rows: both write, a row put in at the top moves 20,000 formulas at both', async () => {
  const at = Date.now(); const { a, b, relay } = await two('long.xlsx', 'long.xlsx'); const opened = Date.now() - at; await a.page.waitForTimeout(1500); for (const p of [a, b]) await p.page.mouse.click(400, 400);
  await Promise.all([cell(a, 'D2', '1000'), cell(b, 'D20001', '2000')]);
  const has = async (p, r, v) => until(`${p.name} ${r} = ${v}`, async () => (await val(p, r)) === v, 60000);
  const f = async (p, r) => p.inner.evaluate((x) => window.Asc.editor.getJsApi().GetActiveSheet().GetRange(x).GetFormula(), r);
  for (const p of [a, b]) { await has(p, 'D2', '1000'); await has(p, 'D20001', '2000'); await has(p, 'F2', '2500'); }
  await quiet(relay); const w = Date.now(); await a.inner.evaluate(() => { window.Asc.editor.asc_findCell('A2'); window.Asc.editor.asc_insertCells(window.Asc.c_oAscInsertOptions.InsertRows); });
  for (const p of [a, b]) { await has(p, 'D20002', '2000'); assert.equal((await f(p, 'F20002')).replace(/\s/g, ''), '=D20002*E20002'); } const moved = Date.now() - w; await fine([a, b]);
  const s0 = Date.now(); const s = await b.save(); assert.ok(/r="F20002"[^>]*><f/.test(unzip(s.bytes, 'xl/worksheets/sheet1.xml')), 'the last formula is in the file, at its new place'); console.log(`   two pages open in ${opened} ms, the row moved at both after ${moved} ms, saved in ${Date.now() - s0} ms`);
});
await t('slides: 80 slides: one writes on the first, one on the last', async () => {
  const { a, b } = await two('long.pptx', 'long.pptx'); await a.page.waitForTimeout(800);
  await onSlide(a, 0); await onSlide(b, 79); await Promise.all([type(a, 'ANNA FIRST'), type(b, 'BEN LAST')]); await allAlike([a, b], ['ANNA FIRST', 'BEN LAST'], 40000); await fine([a, b]);
});

// ---- "Ask Hetu" ----
await t('Ask Hetu is not there while several people have the file open, and is there for one person alone', async () => {
  for (const [name, from] of [['m.docx', 'mixed.docx'], ['s.xlsx', 'blank.xlsx'], ['t.pptx', 'mixed.pptx']]) {
    const { a } = await two(name, from); assert.equal(a.opened.ask, undefined, 'the editor does not offer it'); assert.equal(a.opened.live, '1');
    for (const type of ['askRead', 'askApply', 'askUndo']) { await a.tell(type, { id: 'q1' }); const r = await a.page.evaluate(() => window.answer(['askText', 'askDone', 'askFailed'])); assert.deepEqual([r.type, r.reason], ['askFailed', 'format'], `${type}: refused, no text goes out`); }
    for (const c of k.browser.contexts()) await c.close().catch(() => {});
    const o = await new Person(k, new Relay(), 'o-1', 'O').open(name, file(from), { live: false }); assert.equal(o.opened.ask, '1'); await o.tell('askRead', { id: 'q2' }); assert.equal((await o.page.evaluate(() => window.answer(['askText', 'askFailed']))).type, 'askText'); await o.page.context().close();
  }
});
// ---- one person alone, and copies while several people have it open ----
await t('one person alone, and two together: save, Ctrl+S, download, PDF, CSV and print of all three kinds', async () => {
  for (const live of [false, true]) for (const [name, from, inner] of [['m.docx', 'mixed.docx', 'word/document.xml'], ['s.xlsx', 'mixed.xlsx', 'xl/sharedStrings.xml'], ['t.pptx', 'mixed.pptx', 'ppt/slides/slide1.xml']]) {
    const relay = new Relay(); const p = await new Person(k, relay, 'a-1', 'Anna').open(name, file(from), { live }); const ext = p.ext; if (live) await new Person(k, relay, 'b-1', 'Ben').open(name, file(from));
    await p.page.waitForTimeout(800); if (ext === 'docx') { await behind(p, 'Opening words.'); await type(p, ' WRITTEN', 40); } else if (ext === 'xlsx') { await p.page.mouse.click(400, 600); await cell(p, 'A14', 'WRITTEN'); } else { await onSlide(p, 0); await type(p, ' WRITTEN', 40); }
    await until('unsaved', () => p.dirty()); await p.page.keyboard.press('Control+s'); assert.equal((await p.page.evaluate(() => window.answer(['requestSave'], 5000))).type, 'requestSave');
    const s = await p.save(); assert.ok(unzip(s.bytes, inner).includes('WRITTEN'), `${name}: saved`); assert.equal(s.seq === undefined, !live); if (!live) { await p.tell('clean'); assert.equal(relay.log.length, 0, 'nothing goes out'); }
    for (const [format, purpose] of [[ext, 'download'], ['pdf', 'download'], ...(ext === 'xlsx' ? [['csv', 'download']] : []), ['pdf', 'print']]) {
      const id = `${format}-${purpose}`; await p.tell('export', { id, format, purpose }); const e = await p.page.evaluate(() => window.answer(['exported', 'exportFailed'], 60000));
      assert.deepEqual([e.type, e.id, e.format, e.purpose, e.reason], ['exported', id, format, purpose, undefined], `${name} ${id}`); const b = Buffer.from(e.bytes, 'base64');
      const text = format === 'pdf' ? pdfText(b) : format === 'csv' ? b.toString('utf8') : unzip(e.bytes, inner); assert.ok(text.includes('WRITTEN'), `${name} ${id} has the words`);
    }
    await fine([p]); for (const c of k.browser.contexts()) await c.close().catch(() => {});
  }
});
await end();
