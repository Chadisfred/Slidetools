// Typing and clicking: saves are batched, closed tools stay still, and the launcher is updated in place.
const countWrites = `(function () {
  window.__writes = 0;
  var set = Storage.prototype.setItem;
  Storage.prototype.setItem = function (k, v) { if (k === 'slideToolsSettings') window.__writes++; return set.apply(this, arguments); };
})();`;

module.exports = [
  {
    name: 'typing in a box saves once',
    async run(t) {
      const p = await t.open({ before: countWrites });
      const box = 'section.tool[data-tool=layout] input[type=text]';
      await p.click(box);
      await p.evaluate(() => { window.__writes = 0; });
      await p.keyboard.type('123456789012345678901234567890', { delay: 15 });
      await p.waitForTimeout(600);
      t.budget('typing 30 characters: settings writes', await p.evaluate(() => window.__writes), 1);
      // Closing the panel writes what's waiting
      await p.keyboard.type('4');
      await p.evaluate(() => { window.__writes = 0; window.dispatchEvent(new Event('pagehide')); });
      t.eq(await p.evaluate(() => window.__writes), 1, 'a pending save is written when the panel closes');
    }
  },
  {
    name: 'closed tools do not redraw while typing',
    async run(t) {
      const p = await t.open();
      for (const id of ['arrange', 'resize', 'copies', 'corners', 'match', 'layout']) { await p.evaluate(id => ST.openTool(id), id); await p.waitForTimeout(80); }
      await p.evaluate(() => {
        window.__muts = 0;
        const obs = new MutationObserver(list => { list.forEach(m => { const card = m.target.closest && m.target.closest('section.tool'); if (card && card.hidden) window.__muts++; }); });
        document.querySelectorAll('section.tool').forEach(c => obs.observe(c, { subtree: true, childList: true, characterData: true, attributes: true }));
      });
      await p.click('section.tool[data-tool=layout] input[type=text]');
      await p.keyboard.type('2468', { delay: 20 });
      await p.waitForTimeout(300);
      t.budget('typing: changes inside closed tools', await p.evaluate(() => window.__muts), 0);
    }
  },
  {
    name: 'a tool opened again shows the latest settings and selection',
    async run(t) {
      const p = await t.open();
      await p.evaluate(() => ST.openTool('resize'));
      await p.waitForTimeout(150);
      await p.evaluate(() => ST.openTool('layout'));
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100', '103'], text: null }; ST.refreshSelection(); });
      await p.waitForTimeout(400);
      await p.evaluate(() => ST.openTool('resize'));
      await p.waitForTimeout(200);
      const txt = await p.evaluate(() => document.querySelector('section.tool[data-tool=resize] .tool-body').textContent);
      t.ok(/Selected: 2\.778 x 1\.389/.test(txt), 'Size shows the first selected shape: ' + txt.slice(0, 200));
    }
  },
  {
    name: 'the launcher is updated in place',
    async run(t) {
      const p = await t.open();
      await p.evaluate(() => { window.__btns = [...document.querySelectorAll('#launcher .launch-btn')]; });
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['tbl'], text: null }; ST.refreshSelection(); });
      await p.waitForTimeout(400);
      const same = await p.evaluate(() => { const now = [...document.querySelectorAll('#launcher .launch-btn')]; return now.length === window.__btns.length && now.every((b, i) => b === window.__btns[i]); });
      t.ok(same, 'launcher buttons were rebuilt by a selection change');
      t.eq(await p.evaluate(() => document.querySelector('#launcher .launch-btn[data-tool=tables]').classList.contains('suggest')), true, 'Tables is suggested for a table');
    }
  }
];
