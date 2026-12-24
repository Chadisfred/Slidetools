// Startup: what the panel asks of PowerPoint before anyone clicks, and every tool opening cleanly.
const built = () => [...document.querySelectorAll('#stack .tool')].filter(c => c.querySelector('.tool-body').children.length > 1).length;

module.exports = [
  {
    name: 'startup work',
    async run(t) {
      const p = await t.open({ settle: 1200 });
      const c = await p.evaluate(() => Object.assign({}, window.__count));
      const tools = await p.evaluate(built);
      t.budget('startup: PowerPoint runs (the selection, and the grid saved in the deck)', c.runs, 2);
      t.budget('startup: slide exports', c.exports, 0);
      t.budget('startup: tools built', tools, 1);
    }
  },
  {
    name: 'every tool opens without errors',
    async run(t) {
      const p = await t.open();
      for (const id of t.IDS) {
        await p.evaluate(id => ST.openTool(id), id);
        await p.waitForTimeout(120);
        const ok = await p.evaluate(id => { const c = document.querySelector('section.tool[data-tool=' + id + ']'); return !!c && !c.hidden && c.querySelector('.tool-body').children.length > 1 && !/couldn't start/.test(c.textContent); }, id);
        t.ok(ok, id + ' did not open with its controls');
      }
    }
  },
  {
    name: 'every tool opens in the stacked view at every level',
    async run(t) {
      const levels = {}; t.IDS.forEach(id => { levels[id] = 3; });
      const p = await t.open({ panels: { v: 3, stacked: true, order: t.IDS, levels, folded: {}, hidden: {} } });
      const n = await p.evaluate(() => [...document.querySelectorAll('#stack .tool')].filter(c => !c.hidden && c.querySelector('.tool-body').children.length > 1).length);
      t.eq(n, t.IDS.length, 'tools shown with controls');
    }
  }
];
