// Selection reads: a burst of selection changes is read once.
module.exports = [
  {
    name: 'a burst of selection changes is read once',
    async run(t) {
      const p = await t.open();
      let emits = 0;
      const c = await t.count(p, () => p.evaluate(async () => {
        window.__emits = 0; ST.on('selection', () => window.__emits++);
        window.__m.sel = { shapes: ['100'], text: null };
        for (var i = 0; i < 50; i++) ST.refreshSelection();
      }), 700);
      emits = await p.evaluate(() => window.__emits);
      t.eq(emits, 1, 'selection events');
      t.eq(await p.evaluate(() => ST.selection.count), 1, 'shapes selected');
      t.budget('selection: PowerPoint runs for 50 changes', c.runs, 1);
      t.budget('selection: syncs for one read', c.syncs, 3);
    }
  }
];
