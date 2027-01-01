// 30 Dec 2026 (OF-60): two people in one file, two real browser pages, the real editor. How to run: kit.mjs.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { kit, suite, Relay, Person, until, file, words, alike, quiet, cell } from './kit.mjs';

const k = await kit();
const { t, two, end, tmp, unzip } = suite(k);

await t('docs: both type in the same paragraph at the same moment; both screens end the same, nothing is lost', async () => {
  const { a, b } = await two('letter.docx', 'tpl-letter.docx');
  for (const p of [a, b]) { await p.page.mouse.click(500, 420); await p.page.keyboard.press('Control+Home'); }
  await b.page.keyboard.press('End');
  await Promise.all([a.page.keyboard.type('Aaaa bbbb cccc dddd eeee ', { delay: 45 }), b.page.keyboard.type(' 1111 2222 3333 4444 5555', { delay: 60 })]);
  const x = await alike(a, b, 'Aaaa bbbb cccc dddd eeee ', '1111 2222 3333 4444 5555');
  assert.ok(x);
});
await t('docs: who comes later gets everything typed before, and a file saved by one holds the work of both', async () => {
  const relay = new Relay();
  const a = await new Person(k, relay, 'anna-1', 'Anna').open('letter.docx', file('tpl-letter.docx'));
  await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+Home');
  await a.page.keyboard.type('Typed alone. ', { delay: 20 });
  await until('unsaved shows', () => a.dirty());
  const b = await new Person(k, relay, 'ben-1', 'Ben', { lag: 90 }).open('letter.docx', file('tpl-letter.docx'));
  await alike(a, b, 'Typed alone. ');
  assert.equal(await b.dirty(), true, 'Ben sees that the file has changes that are not saved');
  await b.page.mouse.click(500, 420); await b.page.keyboard.press('Control+End'); await b.page.keyboard.type(' Ben adds this.', { delay: 20 });
  await alike(a, b, 'Ben adds this.');
  // Anna types and Ben saves at once: what is in the file goes up to exactly the number that it says.
  await a.page.keyboard.type('More of Anna. ', { delay: 20 });
  const s = await b.save();
  const xml = words(unzip(s.bytes, 'word/document.xml'));
  assert.ok(xml.includes('Typed alone. ') && xml.includes('Ben adds this.'), xml.slice(0, 300));
  assert.ok(Number(s.seq) > 0);
  await alike(a, b, 'More of Anna. '); await quiet(relay);
  const s2 = await b.save();
  assert.ok(words(unzip(s2.bytes, 'word/document.xml')).includes('More of Anna. '));
  for (const p of [a, b]) await p.tell('liveSaved', { seq: s2.seq });
  await until('nothing unsaved at both', async () => !(await a.dirty()) && !(await b.dirty()));
  await a.page.keyboard.type('x'); await until('unsaved again at both', async () => (await a.dirty()) && (await b.dirty()));
  // A third browser, much later, opens the old file and plays everything again.
  const c = await new Person(k, relay, 'cara-1', 'Cara').open('letter.docx', file('tpl-letter.docx'));
  await until('Cara has the same', async () => (await c.text()) === (await b.text()));
});
await t('docs: a picture of one is seen and saved by the other', async () => {
  const { a, b, relay } = await two('letter.docx', 'tpl-letter.docx');
  await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+End');
  const w = a.inner;
  await w.evaluate(async () => { const c = document.createElement('canvas'); c.width = c.height = 300; const g = c.getContext('2d'); for (let i = 0; i < 300; i++) { g.fillStyle = `hsl(${i * 7} 80% 50%)`; g.fillRect((i * 37) % 300, i, 40, 9); }
    const blob = await new Promise((ok) => c.toBlob(ok, 'image/png')); const f = new File([blob], 'x.png', { type: 'image/png' }); const dt = new DataTransfer(); dt.items.add(f);
    const api = window.editor; await new Promise((ok) => window.parent.HetuOfficeUploadImages([f], (list) => { api.AddImageUrl([list[0].url]); setTimeout(ok, 1500); })); });
  await until('the change came', async () => b.bridge.evaluate(() => !!document.querySelector('iframe[name="frameEditor"]').contentWindow.editor)); await quiet(relay);
  const s = await b.save();
  const f = path.join(tmp, 'p.zip'); fs.writeFileSync(f, Buffer.from(s.bytes, 'base64'));
  const list = execFileSync('unzip', ['-l', f], { encoding: 'utf8' });
  assert.match(list, /word\/media\/[^\s]+\.png/); assert.match(unzip(s.bytes, 'word/document.xml'), /<pic:pic/);
});
await t('sheets: two cells at the same time, a formula follows, and a row put in moves the other person\'s work', async () => {
  const { a, b, relay } = await two('sheet.xlsx', 'blank.xlsx');
  await a.page.waitForTimeout(800); // a sheet takes no keys in the first moment after it opened, also for one person alone
  for (const p of [a, b]) await p.page.mouse.click(400, 400);
  await Promise.all([cell(a, 'A1', '100'), cell(b, 'B1', '250')]);
  await cell(a, 'C1', '=A1+B1');
  await alike(a, b, '100', '250'); await quiet(relay);
  const val = (p, r) => p.inner.evaluate((x) => window.Asc.editor.getJsApi ? window.Asc.editor.getJsApi().GetActiveSheet().GetRange(x).GetText() : '', r);
  await until('350 at both', async () => (await val(a, 'C1')) === '350' && (await val(b, 'C1')) === '350');
  await cell(b, 'A1', '1'); await until('251 at both', async () => (await val(a, 'C1')) === '251' && (await val(b, 'C1')) === '251');
  // Anna puts a row above row 1 while Ben writes in B1.
  await a.inner.evaluate(() => { const api = window.Asc.editor; api.asc_findCell('A1'); api.asc_insertCells(window.Asc.c_oAscInsertOptions.InsertRows); });
  await until('moved at both', async () => (await val(a, 'C2')) === '251' && (await val(b, 'C2')) === '251');
  await cell(b, 'B2', '9'); await until('10 at both', async () => (await val(a, 'C2')) === '10' && (await val(b, 'C2')) === '10');
  const s = await a.save(); assert.match(unzip(s.bytes, 'xl/worksheets/sheet1.xml'), /<f[^>]*>A2\+B2<\/f>/);
});
await t('sheets: the same cell at the same moment: one person gets it, both screens end the same', async () => {
  const { a, b, relay } = await two('sheet.xlsx', 'blank.xlsx');
  await a.page.waitForTimeout(800);
  for (const p of [a, b]) await p.page.mouse.click(400, 400);
  // As people type: Ben is still in the cell when he hears that it is Anna's. His cell closes, his value is not taken.
  const slow = async (p, text) => { await p.inner.evaluate(() => window.Asc.editor.asc_findCell('E5')); await p.page.waitForTimeout(150); await p.page.keyboard.type(text, { delay: 250 }); await p.page.keyboard.press('Enter'); };
  await Promise.all([slow(a, '111'), slow(b, '222')]);
  const x = await alike(a, b, 'E5'); assert.equal((x.match(/"111"|"222"/g) || []).length, 1, x);
  // Faster than the line (a robot, or a very slow line): Ben's value is in his sheet before he hears it. His page says so
  // and opens the file again; then both have the same.
  let ben = b; let again = 0;
  for (let i = 0; i < 6 && again < 2; i++) {
    const ref = `F${7 + i}`; const [x1, y1] = [`33${i}`, `44${i}`];
    await Promise.all([cell(a, ref, x1), cell(ben, ref, y1)]); await quiet(relay); await a.page.waitForTimeout(800);
    assert.equal(await a.page.evaluate(() => got.some((g) => g.type === 'liveFailed')), false, 'Anna, with the quicker line, just goes on');
    if (await ben.page.evaluate(() => got.some((g) => g.type === 'liveFailed' && g.reason === 'again'))) {
      again++; await ben.close(); ben = await new Person(k, relay, `ben-${2 + i}`, 'Ben', { lag: 110 }).open('sheet.xlsx', file('blank.xlsx')); await ben.page.waitForTimeout(800); await ben.page.mouse.click(400, 400);
    }
    const y = await alike(a, ben, ref); assert.ok(y.includes(x1) !== y.includes(y1), y);
  }
  assert.ok(again > 0, 'the case came up');
});
await t('slides: both write on a slide; the other sees it; saved by one with both', async () => {
  const { a, b, relay } = await two('talk.pptx', 'tpl-pitch.pptx');
  const title = async (p, thumb, text) => { // the title of a slide, chosen in the list on the left
    await p.page.mouse.click(175, thumb); await p.page.waitForTimeout(500);
    await p.page.mouse.click(450, 262); await p.page.waitForTimeout(200); await p.page.keyboard.press('End'); await p.page.keyboard.type(text, { delay: 40 });
  };
  await a.page.waitForTimeout(800);
  await Promise.all([title(a, 330, ' ANNA'), title(b, 460, ' BEN')]);
  await alike(a, b, 'ANNA', 'BEN'); await quiet(relay);
  const s = await a.save(); assert.ok(/ANNA/.test(unzip(s.bytes, 'ppt/slides/slide*.xml')) && /BEN/.test(unzip(s.bytes, 'ppt/slides/slide*.xml')));
});
// Both work at once without looking: random keys, new lines, deleting, bold, undo. In the end both have the same file.
let z = Number(process.env.SEED || 5); const rnd = (m) => { z = (z * 1103515245 + 12345) & 0x7fffffff; return z % m; };
// (A formula at a person's speed: the editor's list of names comes a moment after a letter, and a faster Enter chooses from it.)
const wild = async (p, tag, times, kindOf) => {
  const kb = p.page.keyboard;
  for (let i = 0; i < times; i++) {
    switch (rnd(kindOf === 'cell' ? 7 : 11)) {
      case 0: case 1: await kb.type(`${tag}${i} `, { delay: 25 }); if (kindOf === 'cell') await kb.press('Enter'); break;
      case 2: await kb.press(kindOf === 'cell' ? 'Delete' : 'Backspace'); break;
      case 3: await kb.press(['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'][rnd(4)]); break;
      case 4: await kb.press('Control+z'); break;
      case 5: await kb.press('Control+b'); break;
      case 6: await kb.press(['ArrowDown', 'ArrowRight'][rnd(2)]); if (kindOf === 'cell') { await kb.type(`=SUM(A1:B${1 + rnd(4)})`, { delay: 60 }); await p.page.waitForTimeout(500); await kb.press('Enter'); } break;
      case 7: await kb.press('Enter'); break;
      case 8: await kb.press('Control+Shift+ArrowLeft'); await kb.press('Delete'); break;
      case 9: await kb.press(['Home', 'End'][rnd(2)]); break;
      default: await kb.type(tag.repeat(3), { delay: 25 });
    }
    await p.page.waitForTimeout(rnd(120));
  }
};
await t('docs: 2 x 70 random actions at once (typing, deleting, new lines, bold, undo): the same words and the same look at the end', async () => {
  const { a, b, relay } = await two('letter.docx', 'tpl-letter.docx');
  for (const [p, y] of [[a, 400], [b, 640]]) await p.page.mouse.click(500, y);
  await Promise.all([wild(a, 'A', 70, 'word'), wild(b, 'b', 70, 'word')]); await quiet(relay);
  await alike(a, b); const [x, y] = [await a.save(), await b.save()];
  assert.equal(unzip(x.bytes, 'word/document.xml').replace(/ w14:paraId="[^"]*"| w:rsid\w*="[^"]*"/g, ''), unzip(y.bytes, 'word/document.xml').replace(/ w14:paraId="[^"]*"| w:rsid\w*="[^"]*"/g, ''));
});
await t('sheets: 2 x 45 random actions at once: the same cells at the end', async () => {
  const { a, b, relay } = await two('sheet.xlsx', 'blank.xlsx'); await a.page.waitForTimeout(800);
  for (const [p, x] of [[a, 100], [b, 360]]) await p.page.mouse.click(x, 200);
  await Promise.all([wild(a, '1', 45, 'cell'), wild(b, '2', 45, 'cell')]);
  // On a busy machine Enter can take a name from the list of functions (=SUM(A1:B1)+BASE( ...): the cell stays open, and a person who is
  // inside a cell gets the other's work only when it is closed, as in every spreadsheet. So both leave their cell first.
  for (const p of [a, b]) for (let i = 0; i < 2; i++) { await p.page.keyboard.press('Escape'); await p.page.waitForTimeout(200); }
  await quiet(relay);
  let c = b;
  for (const p of [a, b]) if (await p.page.evaluate(() => got.some((g) => g.type === 'liveFailed'))) { await p.close(); c = await new Person(k, relay, 'x-9', 'X').open('sheet.xlsx', file('blank.xlsx')); if (p === a) { await alike(b, c); return; } }
  await alike(a, c);
});
await t('slides: 2 x 40 random actions at once on two slides: the same words at the end', async () => {
  const { a, b, relay } = await two('talk.pptx', 'tpl-pitch.pptx'); await a.page.waitForTimeout(800);
  for (const [p, y] of [[a, 460], [b, 330]]) { await p.page.mouse.click(175, y); await p.page.waitForTimeout(500); await p.page.mouse.click(500, 380); await p.page.waitForTimeout(300); }
  await Promise.all([wild(a, 'A', 40, 'slide'), wild(b, 'b', 40, 'slide')]); await quiet(relay); await alike(a, b);
});
await t('one goes away (closed, or the line is gone): the other goes on, saves, and is alone again', async () => {
  const { a, b, relay } = await two('letter.docx', 'tpl-letter.docx');
  await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+Home'); await a.page.keyboard.type('One. ', { delay: 20 });
  await alike(a, b, 'One. ');
  await a.close();
  await b.page.mouse.click(500, 420); await b.page.keyboard.press('Control+Home'); await b.page.keyboard.type('Two. ', { delay: 20 });
  await until('typed', async () => (await b.text()).includes('Two. '));
  const s = await b.save(); const x = words(unzip(s.bytes, 'word/document.xml')); assert.ok(x.includes('One. ') && x.includes('Two. '));
  const d = await new Person(k, relay, 'anna-2', 'Anna').open('letter.docx', file('tpl-letter.docx'));
  await alike(d, b, 'One. ', 'Two. ');
});
await t('a slow line for some seconds in the middle of typing: everything arrives', async () => {
  const { a, b } = await two('letter.docx', 'tpl-letter.docx');
  for (const p of [a, b]) { await p.page.mouse.click(500, 420); await p.page.keyboard.press('Control+Home'); }
  await b.page.keyboard.press('End');
  let go; b.held = new Promise((ok) => { go = ok; });
  await Promise.all([a.page.keyboard.type('First second third ', { delay: 60 }), b.page.keyboard.type(' Uno dos tres', { delay: 90 })]);
  await a.page.waitForTimeout(4000); b.held = null; go();
  await alike(a, b, 'First second third ', ' Uno dos tres');
});
// 1 Jan 2027 (found in the finished app): after Enter the editor asks for the new paragraph and drops every key until the answer is
// there. With a real line (200 to 600 ms) the first letters of every new line were lost.
await t('docs: new lines with a slow line: every letter typed right after Enter is there', async () => {
  const { a, b } = await two('letter.docx', 'tpl-letter.docx', 30, 300);
  await b.page.mouse.click(500, 420); await b.page.keyboard.press('Control+End');
  for (const line of ['Alpha one two three', 'Bravo four five six', 'Cocoa seven eight']) { await b.page.keyboard.press('Enter'); await b.page.keyboard.type(line, { delay: 50 }); }
  await b.page.keyboard.press('Backspace'); await b.page.keyboard.type('T!', { delay: 50 }); await b.page.keyboard.press('Enter'); await b.page.keyboard.press('Enter'); await b.page.keyboard.type('Delta', { delay: 50 }); await b.page.keyboard.press('Control+b'); await b.page.keyboard.type(' bold', { delay: 50 });
  await alike(a, b, 'Alpha one two three', 'Bravo four five six', 'Cocoa seven eighT!', 'Delta');
  const s = await b.save(); assert.match(words(unzip(s.bytes, 'word/document.xml')), /Alpha one two three\nBravo four five six\nCocoa seven eighT!\n\nDelta bold/);
});
await t('docs: two people write new lines at once, one line is gone for 5 seconds: what was typed comes when it is back, in order', async () => {
  const { a, b } = await two('letter.docx', 'tpl-letter.docx', 60, 700);
  await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+Home'); await b.page.mouse.click(500, 420); await b.page.keyboard.press('Control+End');
  await b.page.keyboard.press('Enter'); await b.page.keyboard.type('First of Ben', { delay: 40 }); let go; b.held = new Promise((ok) => { go = ok; });
  const ben = async () => { for (const l of ['Second of Ben', 'Third of Ben', 'Fourth of Ben']) { await b.page.keyboard.press('Enter'); await b.page.keyboard.type(l, { delay: 70 }); } };
  const anna = async () => { for (const l of ['One of Anna', 'Two of Anna', 'Three of Anna', 'Four of Anna']) { await a.page.keyboard.type(l, { delay: 80 }); await a.page.keyboard.press('Enter'); } };
  await Promise.all([anna(), ben()]); await b.page.waitForTimeout(2000); b.held = null; go();
  const now = await alike(a, b, 'One of Anna', 'Two of Anna', 'Three of Anna', 'Four of Anna', 'First of Ben', 'Second of Ben', 'Third of Ben', 'Fourth of Ben');
  assert.ok(now.indexOf('First of Ben') < now.indexOf('Second of Ben') && now.indexOf('Third of Ben') < now.indexOf('Fourth of Ben'));
});
await t('docs: pasted, chosen and deleted with a slow line: nothing is lost and nothing comes twice', async () => {
  const { a, b } = await two('letter.docx', 'tpl-letter.docx', 30, 400);
  await b.page.mouse.click(500, 420); await b.page.keyboard.press('Control+End'); const kb = b.page.keyboard;
  await kb.press('Enter'); await kb.type('Copy me', { delay: 40 }); await b.page.waitForTimeout(1500);
  await kb.press('Shift+Home'); await kb.press('Control+c'); await kb.press('End'); await kb.press('Enter'); await kb.press('Control+v'); await kb.type(' again', { delay: 40 });
  await kb.press('Enter'); await kb.type('Wrong', { delay: 40 }); await kb.press('Shift+Home'); await kb.type('Right word', { delay: 40 }); await kb.press('Enter'); await kb.type('End of it', { delay: 40 });
  await alike(a, b, 'Copy me again', 'Right word', 'End of it'); assert.ok(!/Wrong/.test(await a.text()));
});
await t('slides: new lines with a slow line: every letter typed right after Enter is there', async () => {
  const { a, b } = await two('talk.pptx', 'tpl-pitch.pptx', 30, 300);
  await b.page.waitForTimeout(800); await b.page.mouse.click(175, 330); await b.page.waitForTimeout(500); await b.page.mouse.click(450, 262); await b.page.waitForTimeout(300); await b.page.keyboard.press('End');
  await b.page.keyboard.type(' ben', { delay: 50 }); for (const line of ['Alpha one', 'Bravo two']) { await b.page.keyboard.press('Enter'); await b.page.keyboard.type(line, { delay: 50 }); }
  await alike(a, b, 'Alpha one', 'Bravo two');
});
await t('sheets: cells typed one after the other with a slow line: every letter is there', async () => {
  const { a, b } = await two('b.xlsx', 'blank.xlsx', 30, 300);
  await b.page.waitForTimeout(800); await b.page.mouse.click(400, 400); await b.page.waitForTimeout(300); // no keys in the first moment after it opened
  for (const w of ['Alpha one', 'Bravo two', 'Cocoa 3', '4711']) { await b.page.keyboard.type(w, { delay: 50 }); await b.page.keyboard.press('Enter'); }
  await alike(a, b, 'Alpha one', 'Bravo two', 'Cocoa 3', '4711');
});
// 1 Jan 2027 (found by the random test above, 3 of 16 runs under load): an undo in a spreadsheet goes out with the next round of saving.
// What was typed between Ctrl+Z and that round was thrown away on its way out: one screen had it, the other never got it.
await t('sheets: Ctrl+Z and typing on at once with a slow line: what was typed reaches the other person', async () => {
  const { a, b, relay } = await two('sheet.xlsx', 'blank.xlsx', 30, 300); await b.page.waitForTimeout(800);
  await b.page.mouse.click(100, 200); const K = b.page.keyboard;
  for (let i = 1; i <= 6; i++) {
    await K.type(`10${i}`, { delay: 30 }); await K.press('Enter'); await quiet(relay); await b.page.waitForTimeout(700); // arrived: nothing of my own is waiting
    await K.press('Control+z'); await K.type(`20${i}`, { delay: 30 }); await K.press('Enter'); await K.type(`30${i}`, { delay: 30 }); await K.press('Enter'); await quiet(relay);
  }
  await alike(a, b, '201', '301', '203', '303', '206', '306');
});
await t('docs: both at exactly the same spot, one with a slow line: the words may be mixed, but no letter is lost and both see the same', async () => {
  // Two cursors on one spot are one place for the editor: what comes in goes in there, also in the middle of a word.
  const { a, b, relay } = await two('letter.docx', 'tpl-letter.docx'); const was = JSON.parse(await a.text())[1][0].t;
  for (const p of [a, b]) { await p.page.mouse.click(500, 420); await p.page.keyboard.press('Control+Home'); }
  let go; b.held = new Promise((ok) => { go = ok; });
  await Promise.all([a.page.keyboard.type('First second third ', { delay: 60 }), b.page.keyboard.type('UNO DOS TRES ', { delay: 90 })]);
  await a.page.waitForTimeout(3000); b.held = null; go(); await quiet(relay);
  const now = JSON.parse(await alike(a, b))[1][0].t.slice(0, -was.length); const letters = (x) => x.replace(/ /g, '');
  assert.equal(letters(now.replace(/[A-EG-Z]/g, '')), 'Firstsecondthird', now); assert.equal(letters(now.replace(/F|[a-z]/g, '')), 'UNODOSTRES', now);
});
await t('a number is missing, or I was counted as gone: the editor stops, can be read, and a copy can still be taken', async () => {
  for (const how of ['order', 'lost']) {
    const relay = new Relay(); const a = await new Person(k, relay, 'anna-1', 'Anna').open('letter.docx', file('tpl-letter.docx'));
    await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+Home'); await a.page.keyboard.type('Mine. ', { delay: 20 });
    await until('handed over', async () => relay.log.length > 3); await quiet(relay);
    if (how === 'order') await a.tell('liveIn', { seq: relay.log.length + 5, at: 1, from: 'x', kind: 'leave' }); else relay.add('anna-1', 'leave');
    assert.equal((await a.page.evaluate(() => window.answer(['liveFailed']))).reason, how);
    const before = relay.log.length; await a.page.waitForTimeout(800);
    await a.page.keyboard.type('zzz'); await a.page.waitForTimeout(500);
    assert.ok(!(await a.text()).includes('zzz'), 'nothing more can be typed'); assert.equal(relay.log.length, before, 'nothing more is sent');
    assert.ok(words(unzip((await a.save()).bytes, 'word/document.xml')).includes('Mine. '));
    await a.page.context().close();
  }
});
await t('another file than the other person\'s: refused, nothing is mixed', async () => {
  const relay = new Relay(); await new Person(k, relay, 'anna-1', 'Anna').open('letter.docx', file('tpl-letter.docx'));
  await assert.rejects(new Person(k, relay, 'ben-1', 'Ben').open('letter.docx', file('tpl-report.docx')), /liveFailed differs/);
});
await t('reading only: opens, nothing can be typed, no messages', async () => {
  const relay = new Relay(); const v = await new Person(k, relay, 'v-1', 'V').open('letter.docx', file('tpl-letter.docx'), { live: false, view: true });
  await v.page.mouse.click(500, 420); await v.page.keyboard.type('zzz'); await v.page.waitForTimeout(500);
  assert.ok(!(await v.text()).includes('zzz')); assert.equal(await v.dirty(), false);
});
await t('one person, a file that is not shared: exactly as before', async () => {
  const relay = new Relay(); const a = await new Person(k, relay, 'a-1', 'A').open('letter.docx', file('tpl-letter.docx'), { live: false });
  await a.page.mouse.click(500, 420); await a.page.keyboard.press('Control+Home'); await a.page.keyboard.type('Alone. ', { delay: 20 });
  await until('unsaved', () => a.dirty()); const s = await a.save();
  assert.ok(words(unzip(s.bytes, 'word/document.xml')).includes('Alone. ')); assert.equal(s.seq, undefined); assert.equal(relay.log.length, 0);
});
await end();
