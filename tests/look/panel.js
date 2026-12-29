// Pictures of every tool and the assembly builder, for tests/compare.js look. LOOK_OUT is the folder they go to.
const fs = require('fs');
const path = require('path');
const OUT = process.env.LOOK_OUT;
const still = p => p.addStyleTag({ content: '*, *::before, *::after { animation: none !important; transition: none !important; caret-color: transparent !important; }' });

const pictures = theme => ({
  name: 'every tool, ' + theme,
  async run(t) {
    fs.mkdirSync(OUT, { recursive: true });
    const levels = {}; t.IDS.forEach(id => { levels[id] = 3; });
    const p = await t.open({ height: 900, panels: { v: 3, open: 'layout', levels, noAutoOpen: true }, settle: 4000 }); // the update dot comes after 3 seconds
    await still(p);
    await p.evaluate(theme => { document.documentElement.setAttribute('data-theme', theme); ST.toast = () => {}; }, theme);
    for (const id of t.IDS) {
      await p.evaluate(id => ST.openTool(id), id);
      await p.waitForTimeout(400);
      await p.screenshot({ path: path.join(OUT, id + '-' + theme + '.png'), fullPage: true });
    }
  }
});

module.exports = [pictures('light'), pictures('dark'), {
  name: 'the assembly builder',
  async run(t) {
    const p = await t.open({ width: 1280, height: 760 });
    await p.goto(t.base + 'assembly.html');
    await still(p);
    await p.waitForTimeout(1500);
    await p.screenshot({ path: path.join(OUT, 'assembly-builder.png') });
    await p.click('#asMode [data-v="edit"]');
    await p.waitForTimeout(800);
    await p.screenshot({ path: path.join(OUT, 'assembly-builder-layers.png') });
  }
}];
