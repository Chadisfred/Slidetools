// Tools built on first open: closed tools still serve their saved lists to the tools that use them.
const style = { id: 1, name: 'Body copy', font: { name: 'Segoe UI', size: 14, color: '#1D1D1F', bold: false, italic: false, underline: 'None', allCaps: false, smallCaps: false, strikethrough: false, superscript: false, subscript: false } };
style.applied = style.font;
const tags = 'window.__tags = ' + JSON.stringify({
  SLIDETOOLS_STYLES_N: '1', SLIDETOOLS_STYLES_0: JSON.stringify([style]),
  SLIDETOOLS_COLOURS_N: '1', SLIDETOOLS_COLOURS_0: JSON.stringify([{ hex: '#123456', name: 'Brand blue' }])
}) + ';';

module.exports = [
  {
    name: 'Tables reads text styles while Text styles is closed, in one batched read',
    async run(t) {
      const p = await t.open({ before: tags });
      const c = await t.count(p, () => p.evaluate(() => ST.openTool('tables')), 500);
      t.eq(await p.evaluate(() => ST.textStyles.list().map(s => s.name)), ['Body copy'], 'text styles read');
      t.eq(await p.evaluate(() => ST.isBuilt('styles')), false, 'Text styles stays unbuilt');
      t.budget('open Tables: PowerPoint runs (saved lists, then the table)', c.runs, 2);
    }
  },
  {
    name: 'Elements shows template and saved colours while Colours is closed',
    async run(t) {
      const p = await t.open({ before: tags, panels: { v: 2, open: 'elements', noAutoOpen: true } });
      await p.waitForTimeout(300);
      const r = await p.evaluate(() => ({
        built: ST.isBuilt('colours'),
        tabs: [...document.querySelectorAll('#elColTabs button')].filter(b => !b.hidden).map(b => b.dataset.v),
        mine: ST._colours.get().map(c => c.hex),
        template: ST._colours.template().length > 0
      }));
      t.eq(r, { built: false, tabs: ['theme', 'template', 'mine'], mine: ['#123456'], template: true });
    }
  },
  {
    name: 'shortcuts work with their tool never opened',
    async run(t) {
      const p = await t.open();
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null }; window.__left = __m.byId('100').left; });
      t.eq(await p.evaluate(() => ST.isBuilt('arrange')), false, 'Position unbuilt');
      await p.evaluate(() => ST._arrange.nudge(1, 0));
      await p.waitForTimeout(300);
      t.ok(await p.evaluate(() => __m.byId('100').left > window.__left), 'shape moved right');
    }
  },
  {
    name: 'Share settings counts every list with the tools closed',
    async run(t) {
      const p = await t.open({ before: tags });
      await p.evaluate(() => ST.openShare());
      await p.waitForTimeout(400);
      const r = await p.evaluate(() => [...document.querySelectorAll('.sheet-check')].map(l => l.textContent.trim().replace(/\s+/g, ' ')));
      t.ok(r.includes('Text styles 1') && r.includes('Colours 1'), 'counts: ' + r.join(', '));
    }
  },
  {
    name: 'a tool opened after a selection shows that selection',
    async run(t) {
      const p = await t.open();
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['tbl'], text: null }; ST.refreshSelection(); });
      await p.waitForTimeout(400);
      await p.evaluate(() => ST.openTool('tables'));
      await p.waitForTimeout(500);
      t.eq(await p.evaluate(() => document.querySelectorAll('#tblRoles .role-chip').length), 4, 'role chips');
    }
  },
  {
    name: 'saved lists split into parts and read back',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(async () => {
        var big = []; for (var i = 0; i < 300; i++) big.push({ id: i, name: 'Style ' + i });
        await ST.tagStore.save('SLIDETOOLS_TEST', big);
        var n1 = +__m.presTags.SLIDETOOLS_TEST_N;
        await ST.tagStore.save('SLIDETOOLS_TEST', big.slice(0, 2));
        var n2 = +__m.presTags.SLIDETOOLS_TEST_N, leftover = Object.keys(__m.presTags).filter(k => /^SLIDETOOLS_TEST_\d+$/.test(k)).length;
        ST.tagStore.clear();
        var back = await ST.tagStore.get('SLIDETOOLS_TEST');
        return { n1: n1 > 1, n2, leftover, back: back.map(s => s.name) };
      });
      t.eq(r, { n1: true, n2: 1, leftover: 1, back: ['Style 0', 'Style 1'] });
    }
  }
];
