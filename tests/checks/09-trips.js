// Round trips to PowerPoint for the heavier actions, and the same results as before.
// The expected results live in tests/fixtures/*.json. Run with UPDATE_SNAPSHOTS=1 to write them again.
const fs = require('fs');
const path = require('path');

function snapshot(t, name, actual) {
  const file = path.join(__dirname, '..', 'fixtures', name + '.json');
  if (process.env.UPDATE_SNAPSHOTS || !fs.existsSync(file)) { fs.writeFileSync(file, JSON.stringify(actual, null, 1) + '\n'); return; }
  t.eq(actual, JSON.parse(fs.readFileSync(file, 'utf8')), name + ' differs from tests/fixtures/' + name + '.json');
}

// Everything a table's formatting can change, as plain data.
const readTables = () => {
  const out = [];
  __m.slides.forEach(sl => sl.shapesArr.forEach(sh => {
    if (!sh.table) return;
    const t = sh.table, pick = (o, keys) => { const r = {}; keys.forEach(k => { if (o && o[k] !== undefined) r[k] = o[k]; }); return r; };
    out.push({
      id: sh.id, tag: sh.tagStore.SLIDETOOLS_TABLE || null, settings: Object.assign({}, t.styleSettings),
      values: t.values, colW: t.colW, rowH: t.rowH,
      cells: t.cells.map(row => row.map(c => ({
        b: ['top', 'bottom', 'left', 'right'].map(s => pick(c.borders[s], ['color', 'weight', 'transparency', 'dashStyle'])),
        fill: pick(c.fill, ['type', 'color']), font: Object.assign({}, c.font),
        m: pick(c.margins, ['_left', '_right', '_top', '_bottom']), h: c.horizontalAlignment, v: c.verticalAlignment
      })))
    });
  }));
  return out;
};

module.exports = [
  {
    name: 'Tables Update all on three linked tables',
    async run(t) {
      const p = await t.open({ storage: { slideToolsLineMode: 'normal' }, panels: { v: 2, open: 'tables', noAutoOpen: true, levels: { tables: 2 } } });
      await p.evaluate(async () => {
        await ST._tables.ensure();
        const d = ST._tables.defaultProps(), sized = JSON.parse(JSON.stringify(d));
        sized.size.on = true; sized.size.fitColumns = true;
        await ST._tables.put([{ id: 1, name: 'Plain', props: d, applied: null }, { id: 2, name: 'Sized', props: sized, applied: null }]);
        __m.byId('tbl').tags.add('SLIDETOOLS_TABLE', JSON.stringify({ s: 1 }));
        __m.byId('tbl2').tags.add('SLIDETOOLS_TABLE', JSON.stringify({ s: 2 }));
        const sh = __m.slides[2].shapes.addTable(4, 3, { values: [['Item', ' Cost ', 'Share'], ['Paper ', '1.5', '10%'], [' Ink', '12.25', '5%'], ['Total', '13.75', '15%']] });
        sh.tags.add('SLIDETOOLS_TABLE', JSON.stringify({ s: 2, r: 'LDD' }));
      });
      await p.waitForTimeout(300);
      const c = await t.count(p, async () => {
        await p.click('#tblUpdate');
        await p.waitForFunction(() => /Updated 3 linked tables/.test((document.querySelector('.toast') || {}).textContent || ''), null, { timeout: 5000 });
      }, 400);
      snapshot(t, 'tables-update-all', await p.evaluate(readTables));
      t.budget('Tables Update all, 3 tables: syncs', c.syncs, 21);
    }
  },
  {
    name: 'Tables Insert table from pasted cells',
    async run(t) {
      const p = await t.open({ storage: { slideToolsLineMode: 'normal' }, panels: { v: 2, open: 'tables', noAutoOpen: true } });
      await p.fill('#tblPaste', 'Region\tSales\tGrowth\nNorth\t1,200.5\t4%\nSouth\t980\t-2%\nTotal\t2,180.5\t1%');
      await p.dispatchEvent('#tblPaste', 'input');
      const c = await t.count(p, async () => { await p.click('#tblInsert'); await p.waitForTimeout(800); }, 300);
      snapshot(t, 'tables-insert', await p.evaluate(readTables));
      t.budget('Tables Insert table: syncs', c.syncs, 14);
    }
  },
  {
    name: 'colouring styled and plain text in four shapes',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'colours', noAutoOpen: true } });
      await p.evaluate(async () => {
        const f = { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false };
        ST._styles.set([{ id: 1, name: 'Body', font: f, applied: f }]);
        await PowerPoint.run(ctx => { ['100', '102'].forEach(id => ST.textStyles.writeToShape(__m.byId(id), 1, '')); return ctx.sync(); });
        __m.selSlide = 's1'; __m.sel = { shapes: ['100', '101', '102', '103'], text: null }; ST.refreshSelection();
      });
      await p.waitForTimeout(400);
      await p.click('#colTarget [data-v=text]');
      const c = await t.count(p, () => p.click('#colTheme .swatch:nth-child(6)'), 500);
      const state = await p.evaluate(() => ['100', '101', '102', '103'].map(id => { const s = __m.byId(id); return { id, colors: s.chars.map(ch => ch.font.color).join(','), tag: s.tagStore.SLIDETOOLS_USES || null }; }));
      snapshot(t, 'colour-text', state);
      t.budget('colour text in 4 shapes, 2 styled: syncs', c.syncs, 4);
    }
  },
  {
    name: 'theme read across Colours, Elements and Typography',
    async run(t) {
      const p = await t.open();
      const c = await t.count(p, async () => {
        await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null }; ST.refreshSelection(); });
        await p.waitForTimeout(300);
        for (const id of ['colours', 'elements', 'typography']) { await p.evaluate(id => ST.openTool(id), id); await p.waitForTimeout(500); }
      }, 300);
      t.budget('Colours, Elements and Typography: slide exports', c.exports, 2);
    }
  },
  {
    name: 'Tables names a setting PowerPoint refuses',
    async run(t) {
      const p = await t.open({ storage: { slideToolsLineMode: 'normal' }, panels: { v: 2, open: 'tables', noAutoOpen: true } });
      await p.fill('#tblPaste', 'A\tB\nx\t1\ny\t2');
      await p.dispatchEvent('#tblPaste', 'input');
      await p.evaluate(() => { window.__rejectPadding = true; });
      await p.click('#tblInsert'); await p.waitForTimeout(900);
      t.eq(await p.evaluate(() => document.querySelector('.toast').textContent), "Added a 3 x 2 table at the grid area. PowerPoint didn't accept the padding settings, so those were left as they were.", 'message');
      t.eq(await p.evaluate(() => __m.slides[0].shapesArr.filter(s => /^new/.test(s.id))[0].table.cells[0][0].font.bold), true, 'the other settings still applied');
    }
  },
  {
    name: 'colouring styled text with mixed colours keeps each part right',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'colours', noAutoOpen: true } });
      await p.evaluate(async () => {
        const f = { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false };
        const g = Object.assign({}, f, { color: '#0071E3', bold: true });
        ST._styles.set([{ id: 1, name: 'Body', font: f, applied: f }, { id: 2, name: 'Lead', font: g, applied: g }]);
        await PowerPoint.run(ctx => {
          ST.textStyles.writeToShape(__m.byId('101'), 1, '');
          return ctx.sync();
        });
        // Part of the text in a second style, and a few characters coloured by hand
        const s = __m.byId('101'), lead = s.chars.slice(14, 20).map(c => c.font);
        const enc = ST.styleCode.encode;
        lead.forEach(fo => { fo.color = enc('#0071E3', 2); fo.bold = true; });
        s.tagStore.SLIDETOOLS_USES = '1,2';
        s.chars.slice(25, 28).forEach(c => { c.font.color = '#FF0000'; });
        __m.selSlide = 's1'; __m.sel = { shapes: ['101'], text: null }; ST.refreshSelection();
      });
      await p.waitForTimeout(400);
      await p.click('#colTarget [data-v=text]');
      const c = await t.count(p, () => p.click('#colTheme .swatch:nth-child(7)'), 500);
      const s = await p.evaluate(() => { const sh = __m.byId('101'); return { colors: sh.chars.map(ch => ch.font.color), tag: sh.tagStore.SLIDETOOLS_USES }; });
      snapshot(t, 'colour-text-mixed', s);
      t.budget('colour mixed styled text in 1 shape: syncs', c.syncs, 5);
    }
  },
  {
    name: 'colouring a long styled text keeps hand coloured parts plain',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'colours', noAutoOpen: true } });
      const r = await p.evaluate(async () => {
        const f = { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false };
        ST._styles.set([{ id: 1, name: 'Body', font: f, applied: f }]);
        const sh = __m.shape('TextBox', [['x'.repeat(900), {}]]);
        __m.slides[0].shapesArr.push(sh);
        await PowerPoint.run(ctx => { ST.textStyles.writeToShape(sh, 1, ''); return ctx.sync(); });
        sh.chars.slice(600, 610).forEach(c => { c.font.color = '#FF0000'; });
        __m.selSlide = 's1'; __m.sel = { shapes: [sh.id], text: null }; ST.refreshSelection();
        await new Promise(res => setTimeout(res, 400));
        document.querySelector('#colTarget [data-v=text]').click();
        document.querySelector('#colTheme .swatch:nth-child(6)').click();
        await new Promise(res => setTimeout(res, 600));
        const id = c => ST.styleCode.decodeId(c.font.color);
        return { linked: sh.chars.filter(c => id(c) === 1).length, plain: sh.chars.slice(600, 610).every(c => c.font.color === '#ED7D31') };
      });
      t.eq(r, { linked: 890, plain: true });
    }
  }
];
