// The regrouped panel: four groups of tools, Snap as its own tool, the ruler, and the builder's wrapped names.
const groupNow = p => p.evaluate(() => {
  const box = [...document.querySelectorAll('.launch-tools')].filter(b => b.offsetWidth);
  return { tabs: [...document.querySelectorAll('#launchTabs button.on')].map(b => b.dataset.v), tools: box.flatMap(b => [...b.children].map(x => x.dataset.tool)) };
});
const ARRANGE = ['resize', 'snap', 'arrange', 'layout', 'copies'];

module.exports = [
  {
    name: 'the launcher has four groups and follows the open tool',
    async run(t) {
      const p = await t.open({ panels: { v: 3, open: 'layout', noAutoOpen: true } });
      t.eq(await groupNow(p), { tabs: ['arrange'], tools: ARRANGE }, 'Grid opens in Arrange');
      const all = await p.evaluate(() => [...document.querySelectorAll('.launch-btn')].map(b => b.dataset.tool));
      t.eq(all, t.IDS, 'every tool is in a group');
      await p.click('#launchTabs [data-v=style]');
      t.eq((await groupNow(p)).tools, ['typography', 'colours', 'styles', 'shapestyles', 'corners'], 'Style shows its tools');
      t.eq(await p.evaluate(() => ST.isOpen('layout')), true, 'looking at another group keeps the open tool');
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null }; ST.refreshSelection(); });
      await p.waitForTimeout(400);
      t.eq((await groupNow(p)).tabs, ['style'], 'a selection does not switch the group back');
      await p.evaluate(() => ST.openTool('tables'));
      t.eq((await groupNow(p)).tabs, ['insert'], 'a tool opened from code shows its group');
      await p.click('#launchTabs [data-v=arrange]');
      await p.evaluate(() => ST.openTool('tables'));
      t.eq((await groupNow(p)).tabs, ['insert'], 'opening the open tool again shows its group');
      const cut = await p.evaluate(() => [...document.querySelectorAll('#launchTabs button')].flatMap(tab => { tab.click(); return [...document.querySelectorAll('.launch-btn')].filter(b => b.offsetWidth && b.scrollWidth > b.clientWidth + 1).map(b => b.dataset.tool); }));
      t.eq(cut, [], 'names that do not fit their button');
    }
  },
  {
    name: 'dragging a pinned tool leaves the groups alone',
    async run(t) {
      const p = await t.open({ height: 2600, panels: { v: 3, open: null, pinned: { resize: true, arrange: true }, noAutoOpen: true } });
      const shown = () => p.evaluate(() => [...document.querySelectorAll('section.tool')].filter(s => s.offsetHeight).map(s => s.dataset.tool));
      t.eq(await shown(), ['resize', 'arrange'], 'pinned tools show in the order they were pinned');
      await p.waitForTimeout(400);
      const moving = () => p.evaluate(() => [...document.querySelectorAll('section.tool')].filter(s => s.offsetHeight && s.getAnimations().length).map(s => s.dataset.tool));
      await p.evaluate(() => ST.openTool('typography'));
      t.eq(await moving(), ['typography'], 'only the opened tool plays its opening');
      await p.waitForTimeout(400);
      await p.click('section.tool[data-tool=resize] .fold-btn');
      t.eq(await moving(), [], 'closing a pinned tool leaves the others still');
      await p.click('section.tool[data-tool=typography] .fold-btn');
      await p.evaluate(() => { ST.pinTool('resize'); });
      t.eq(await shown(), ['arrange', 'resize'], 'a tool pinned later comes after');
      const grip = await p.locator('section.tool[data-tool=resize] .grip').boundingBox(), top = await p.locator('section.tool[data-tool=arrange]').boundingBox();
      await p.mouse.move(grip.x + 4, grip.y + 4);
      await p.mouse.down();
      await p.mouse.move(grip.x + 4, top.y + 6, { steps: 5 });
      await p.mouse.up();
      t.eq(await shown(), ['resize', 'arrange'], 'the dragged tool comes first');
      await p.click('#launchTabs [data-v=arrange]');
      t.eq((await groupNow(p)).tools, ARRANGE, 'the buttons keep their places');
    }
  },
  {
    name: 'in one list, a tool opened from another tool shows below the bar',
    async run(t) {
      const p = await t.open({ height: 700, panels: { v: 3, stacked: true, folded: {}, noAutoOpen: true } });
      const r = await p.evaluate(() => { ST.openTool('colours'); return [document.querySelector('.topbar').getBoundingClientRect().bottom, document.querySelector('section.tool[data-tool=colours]').getBoundingClientRect().top]; });
      t.ok(r[1] >= r[0] && r[1] < r[0] + 24, 'bar ends and tool starts at ' + r);
    }
  },
  {
    name: 'a tool that opens below pinned ones scrolls to a gap under the bar',
    async run(t) {
      const p = await t.open({ height: 600, panels: { v: 3, open: null, pinned: { resize: true, arrange: true }, noAutoOpen: true } });
      const gap = await p.evaluate(async () => { ST.openTool('typography'); await new Promise(r => setTimeout(r, 500)); return Math.round(document.querySelector('section.tool[data-tool=typography]').getBoundingClientRect().top - document.querySelector('.topbar').getBoundingClientRect().bottom); });
      t.eq(gap, 8, 'gap under the bar');
    }
  },
  {
    name: 'on a small screen the settings menu scrolls to its last entry, and tool names fit',
    async run(t) {
      const p = await t.open({ width: 300, height: 700 });
      const cut = await p.evaluate(() => [...document.querySelectorAll('section.tool')].map(s => { ST.openTool(s.dataset.tool); const e = s.querySelector('.tool-title'); return e.scrollWidth > e.clientWidth ? e.textContent : ''; }).filter(Boolean));
      t.eq(cut, [], 'names that are cut off');
      await p.click('#settingsBtn');
      const r = await p.evaluate(() => { const m = document.querySelector('.menu'); m.scrollTop = m.scrollHeight; const b = m.getBoundingClientRect(), l = m.querySelector('button:last-child').getBoundingClientRect(); return [b.top >= 0, l.bottom <= window.innerHeight]; });
      t.eq(r, [true, true], 'the menu and its last entry are on the screen');
    }
  },
  {
    name: 'every tool starts when the panel opens with it',
    async run(t) {
      const p = await t.open({ height: 3000, panels: { v: 3, stacked: true, folded: {}, noAutoOpen: true } });
      const bad = await p.evaluate(() => [...document.querySelectorAll('section.tool')].filter(s => s.textContent.includes("couldn't start")).map(s => s.dataset.tool));
      t.eq(bad, [], 'tools that did not start');
    }
  },
  {
    name: 'an arrangement saved before the groups keeps its choices',
    async run(t) {
      const p = await t.open({ panels: { v: 2, order: ['assembly', 'corners', 'layout', 'resize'], open: 'resize', pinned: { arrange: true }, hidden: { animate: true, match: true, deckcheck: true }, levels: { resize: 3 }, noAutoOpen: true } });
      t.eq((await groupNow(p)).tools, ARRANGE, 'tools take the new order');
      const r = await p.evaluate(() => ({ open: ST.isOpen('resize'), pinned: ST.isOpen('arrange'), level: ST.levelOf('resize'), finish: document.querySelector('#launchTabs [data-v=finish]').hidden }));
      t.eq(r, { open: true, pinned: true, level: 3, finish: true }, 'open, pinned, level and hidden tools stay, and an empty group has no tab');
      await p.click('section.tool[data-tool=resize] .menu-btn');
      await p.click('.menu button:has-text("Move later")');
      t.eq((await groupNow(p)).tools, ['snap', 'resize', 'arrange', 'layout', 'copies'], 'Move later moves inside the group');
    }
  },
  {
    name: 'the ruler counts to the new size and lands on it',
    async run(t) {
      const p = await t.open();
      await p.evaluate(() => { __m.selSlide = 's1'; __m.sel = { shapes: ['100'], text: null }; ST.refreshSelection(); });
      await p.waitForTimeout(400);
      const seen = await p.evaluate(async () => {
        const was = document.getElementById('ruler').textContent, seen = [];
        const o = new MutationObserver(() => seen.push(document.getElementById('ruler').textContent)); o.observe(document.getElementById('ruler'), { childList: true, characterData: true, subtree: true });
        __m.byId('100').width = 288; __m.byId('100').height = 72; ST.refreshSelection();
        await new Promise(r => setTimeout(r, 900));
        return { was, steps: seen.length, now: document.getElementById('ruler').textContent, busy: document.getElementById('ruler').getAttribute('aria-busy') };
      });
      t.ok(seen.steps > 2, 'the numbers count: ' + JSON.stringify(seen));
      t.ok(/^4 \u00d7 1 in/.test(seen.now) && seen.busy === null, 'the last reading is the real size: ' + JSON.stringify(seen));
    }
  },
  {
    name: 'one glide outline marks the choice in every group of buttons',
    async run(t) {
      const p = await t.open({ panels: { stacked: true, v: 3, levels: { layout: 3, arrange: 3 } }, height: 3000 });
      await p.waitForTimeout(500);
      const off = await p.evaluate(() => [...document.querySelectorAll('.seg')].filter(g => g.offsetWidth && g.querySelectorAll(':scope > .on').length === 1 && !g.querySelector(':scope > [hidden]')).map(g => {
        const on = g.querySelector(':scope > .on'), cs = getComputedStyle(g, '::before'), x = new DOMMatrix(cs.transform).e + 2;
        return cs.opacity === '1' && Math.abs(x - on.offsetLeft) < 1.5 && Math.abs(parseFloat(cs.width) - on.offsetWidth) < 1.5 ? '' : (g.id || g.className) + ' ' + x + ' for ' + on.offsetLeft;
      }).filter(Boolean));
      t.eq(off, [], 'outlines beside their button');
    }
  },
  {
    name: 'builder layer names wrap, stay one line of text, and Backspace edits them',
    async run(t) {
      const p = await t.open({ width: 1175, height: 676 });
      await p.goto(t.base + 'assembly.html');
      await p.waitForSelector('#asShelf details', { state: 'attached' });
      await p.click('#asMode [data-v="edit"]');
      const cut = await p.evaluate(() => [...document.querySelectorAll('.as-row [data-f=text]')].filter(e => e.scrollHeight > e.clientHeight + 2).map(e => e.value));
      t.eq(cut, [], 'names that are cut off');
      await p.click('#asType [data-v="roof"]');
      const thick = await p.evaluate(() => [...document.querySelectorAll('#asStarts option')].flatMap(o => { const m = document.getElementById('asStarts'); m.value = o.value; m.dispatchEvent(new Event('change', { bubbles: true })); return [...document.querySelectorAll('.as-row .as-th')].filter(e => e.scrollWidth > e.clientWidth).map(e => e.value); }));
      t.eq(thick, [], 'thicknesses that are cut off');
      await p.click('#asType [data-v="wall"]');
      const name = '.as-row[data-i="1"] [data-f="text"]', count = () => p.evaluate(() => ST._assemblyDialog.state().layers.length), n = await count();
      await p.fill(name, 'Air\nspace!');
      await p.press(name, 'Backspace');
      t.eq(await p.evaluate(() => ST._assemblyDialog.state().layers[1].text), 'Air space', 'a pasted line break becomes a space, Backspace takes one letter');
      t.eq(await count(), n, 'no layer was removed');
      await p.press(name, 'Enter');
      await p.press(name, 'Backspace');
      t.eq(await p.evaluate(() => ST._assemblyDialog.state().layers[1].text), 'Air spac', 'Enter adds nothing and leaves the cursor in the name');
      t.eq(await count(), n, 'Backspace after Enter keeps the layer');
      await p.selectOption('#asStarts', '1');
      await p.hover(name);
      await p.click(name);
      await p.type(name, 'x');
      t.eq(await p.evaluate(() => [document.getElementById('asStarts').value, document.getElementById('asSheet').classList.contains('focus'), document.querySelectorAll('#asSheet .lit').length > 0]), ['', true, true], 'an edited starter can be picked again, and the layer stays picked out while its name is typed');
      await p.waitForTimeout(300);
      t.eq(await p.evaluate(() => getComputedStyle(document.querySelector('#asSheet [data-i]:not(.lit)')).fill), 'rgba(255, 255, 255, 0.72)', 'the other layers are covered in white');
      await p.evaluate(() => document.documentElement.dispatchEvent(new PointerEvent('pointerleave')));
      t.eq(await p.evaluate(() => document.getElementById('asSheet').classList.contains('focus')), false, 'nothing is picked out once the mouse leaves the builder');
      await p.selectOption('#asStarts', '1');
      t.eq(await p.evaluate(() => [ST._assemblyDialog.state().start, document.querySelector('#asStarts option[value=""]')]), [1, null], 'a starter is picked from the menu');
      await p.click('.as-row[data-i="1"] [data-f="text"]');
      const mats = () => p.evaluate(() => ST._assemblyDialog.state().layers.map(l => l.m).join()), before = await mats();
      await p.focus('#asStarts');
      for (const k of ['Alt+ArrowDown', 'Escape', 'Delete']) await p.keyboard.press(k);
      t.eq(await mats(), before, 'keys pressed in the menu leave the layers alone');
      await p.selectOption('#asStarts', '-1');
      t.eq(await p.evaluate(() => document.getElementById('asStarts').value), '-1', 'New is picked');
      await p.fill('#asRows [data-f="frame"]', '2x8 wood studs');
      t.eq(await p.evaluate(() => document.getElementById('asStarts').value), '', 'a changed New is your own assembly');
    }
  }
];
