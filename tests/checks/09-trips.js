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
      t.budget('Tables Update all, 3 tables: syncs', c.syncs, 60);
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
      t.budget('Tables Insert table: syncs', c.syncs, 30);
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
      t.budget('colour text in 4 shapes, 2 styled: syncs', c.syncs, 12);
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
      t.budget('Colours, Elements and Typography: slide exports', c.exports, 3);
    }
  }
];
