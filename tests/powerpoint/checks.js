// What run.js checks in the real PowerPoint. Each check starts on a new blank slide. t.ppt makes shapes and
// reads them back through PowerPoint itself, t.p is the panel.
const fs = require('fs');
const path = require('path');
const rect = (name, o) => Object.assign({ name, left: 200, top: 150, width: 200, height: 100, rotation: 0, fill: '#0071E3' }, o);
// The box you see for a shape turned a quarter turn
const seen = s => [s.left + s.width / 2 - s.height / 2, s.top + s.height / 2 - s.width / 2, s.height, s.width];
const firstCell = p => p.evaluate(() => { const g = ST.calculate(); return [g.left, g.top, g.widths[0], g.heights[0]].map(v => v * 72); });

module.exports = [
  { name: 'The panel\'s own self test passes', async run(t) {
    if (!await t.p.evaluate(() => !!(ST.selfcheck && ST.selfcheck.run))) return 'this version has no self test';
    let r = await t.p.evaluate(() => ST.selfcheck.run());
    if (r.interrupted) r = await t.p.evaluate(() => ST.selfcheck.run()); // a click elsewhere skips tests
    fs.writeFileSync(path.join(t.OUT, 'selfcheck.json'), JSON.stringify(r, null, 1));
    t.eq(r.results.filter(x => x.state !== 'pass').map(x => x.name + ': ' + x.state + ' ' + x.detail), [], 'self test');
  } },
  { name: 'Every tool opens and its text fits', async run(t) {
    for (const id of await t.p.$$eval('.launch-btn', b => b.map(x => x.dataset.tool))) {
      await t.open(id); await t.wait(400);
      const r = await t.p.evaluate(id => { const c = document.querySelector('section.tool[data-tool=' + id + ']'); return { tall: c.querySelector('.tool-body').offsetHeight > 20, cut: [...c.querySelectorAll('button')].filter(b => b.offsetWidth && b.scrollWidth > b.clientWidth + 1).map(b => b.textContent) }; }, id);
      t.eq(r, { tall: true, cut: [] }, id);
    }
  } },
  { name: 'Fit selection puts a turned shape where it looks', async run(t) {
    t.ppt('rect', rect('Turned', { rotation: 90 }));
    await t.open('layout', { edgeOutline: false }); await t.select('Turned');
    await t.click('#fit');
    t.near(seen(t.shape('Turned')), await firstCell(t.p), 'the box you see fills the first cell');
  } },
  { name: 'Snap puts a turned shape on the grid where it looks', async run(t) {
    t.ppt('rect', rect('Turned', { left: 203.3, top: 151.7, rotation: 90 }));
    await t.open('snap', { arrSnap: 'fine', arrSnapEdges: false, edgeOutline: false }); await t.select('Turned');
    await t.click('#arrSnap');
    const s = t.shape('Turned'), g = await t.p.evaluate(() => { const g = ST.calculate(); return [g.left * 72, g.top * 72, g.spacing * 72]; });
    t.near([s.width, s.height], [200, 100], 'the size stays');
    const off = [0, 1].map(i => { const n = (seen(s)[i] - g[i]) / g[2]; return (n - Math.round(n)) * g[2]; });
    t.near(off, [0, 0], 'the corner you see is on a grid step');
  } },
  { name: 'Fit selection measures to the outline', async run(t) {
    t.ppt('rect', rect('Outlined', { line: '#333333', weight: 6 }));
    await t.open('layout', { edgeOutline: true }); await t.select('Outlined');
    await t.click('#fit');
    const s = t.shape('Outlined'), c = await firstCell(t.p);
    t.near([s.left - 3, s.top - 3, s.width + 6, s.height + 6], c, 'the outside of the outline fills the first cell');
    await t.open('layout', { edgeOutline: false });
  } },
  { name: 'Colours swaps fill and outline, then clears the outline', async run(t) {
    t.ppt('rect', rect('Card', { line: '#FFC000', weight: 2 }));
    await t.open('colours'); await t.select('Card');
    await t.click('#colQuick [data-v=swap]', /Swapped/);
    let s = t.shape('Card'); t.eq([s.fill, s.line], ['#FFC000', '#0071E3'], 'swapped');
    await t.click('#colQuick [data-v=noline]');
    s = t.shape('Card'); t.eq([s.fill, s.line], ['#FFC000', null], 'no outline');
  } },
  { name: 'Margin picks reach the text box', async run(t) {
    t.ppt('rect', rect('Words', { text: 'Margins' }));
    await t.open('typography'); await t.select('Words');
    const want = await t.p.evaluate(() => ST.evaluatePt('g/4'));
    await t.click('#tyMPick [data-v="g/4"]');
    t.near(t.shape('Words').margins, [want, want, want, want], 'g/4 on every side');
  } },
  { name: 'Stat tiles pasted from a sheet take the shape\'s place', async run(t) {
    t.ppt('rect', rect('Spot', { left: 60, top: 180, width: 800, height: 160 }));
    await t.open('elements', { elKind: 'tiles', elTiles: '' }); await t.select('Spot');
    await t.p.$eval('#elTiles [data-row="0"][data-cell="0"]', e => {
      const d = new DataTransfer(); d.setData('text/plain', '40\tsites\n120\tmarkets\n7\tteams');
      e.dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true }));
    });
    await t.click('#elPlaceBtn');
    const all = t.ppt('shapes'), text = JSON.stringify(all);
    t.eq(['40', 'sites', '120', 'markets', '7', 'teams'].filter(w => !text.includes(w)), [], 'missing words');
    t.ok(!all.some(s => s.name === 'Spot'), 'the rectangle is replaced');
  } },
  { name: 'Replacing an animation keeps the click order', async run(t) {
    ['A', 'B', 'C'].forEach((n, i) => t.ppt('rect', rect(n, { left: 60 + i * 280 })));
    const fade = { anKeys: '', anKind: 'entr', anFade: true, anMove: true, anScale: false, anStart: 'click', anReplace: true }, pop = Object.assign({}, fade, { anMove: false, anScale: true });
    for (const [state, names] of [[fade, ['A']], [fade, ['C']], [pop, ['A', 'B']]]) {
      await t.open('animate', state); await t.select(...names); await t.click('#anApply');
    }
    t.eq(t.ppt('effects').map(e => e.name + ' ' + (e.trigger === 1 ? 'click' : 'with')), ['A click', 'B with', 'C click'], 'play order');
  } },
  { name: 'Deck check finds, fixes and undoes', async run(t) {
    t.ppt('rect', rect('Off', { left: 203.3, top: 151.7, line: '#333333', weight: 1 }));
    await t.open('deckcheck', { dcScope: 'slide' });
    const rows = () => t.p.$$eval('#dcList .dc-row', r => r.length), check = async () => { await t.p.click('#dcRun'); await t.p.waitForFunction(() => ST._deckcheck.found() && !document.getElementById('dcRun').disabled); await t.wait(3000); };
    await check();
    t.ok(await rows() >= 2, 'finds the outline and the place off the grid, found ' + await rows());
    await t.p.click('#dcList .dc-row[data-kind=outline] .dc-fix'); await t.wait(1500);
    t.eq(t.shape('Off').line, null, 'Fix turns the outline off');
    t.ppt('undo');
    t.eq(t.shape('Off').line, '#333333', 'Undo brings it back');
    await check(); await t.p.click('#dcFixAll'); await t.wait(3000); await check();
    t.eq(await rows(), 0, 'left after Fix all');
  } },
  { name: 'A print colour photo looks as PowerPoint inserts it', async run(t) {
    const b64 = fs.readFileSync(path.join(t.ROOT, 'tests/fixtures/cmyk.b64'), 'utf8').trim(), file = path.join(t.OUT, 'cmyk.jpg');
    fs.writeFileSync(file, Buffer.from(b64, 'base64'));
    const look = name => { const f = path.join(t.OUT, name); t.ppt('export', { file: f }); return fs.readFileSync(f).toString('base64'); };
    t.ppt('picture', { file, name: 'Own', left: 240, top: 90, width: 480, height: 360 });
    const own = look('cmyk-powerpoint.png');
    t.ppt('slide'); t.ppt('rect', rect('Frame', { left: 240, top: 90, width: 480, height: 360 }));
    await t.open('images'); await t.select('Frame');
    await t.p.evaluate(b => { document.getElementById('toast').textContent = ''; return ST._images.place(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], 'print.jpg', { type: 'image/jpeg' })); }, b64);
    await t.p.waitForFunction(() => /Placed the picture|Couldn't/.test(document.getElementById('toast').textContent), null, { timeout: 30000 });
    const ours = look('cmyk-slidetools.png');
    // The average colour difference, 0 to 255, over the middle of the slide
    const diff = await t.p.evaluate(async two => {
      const px = await Promise.all(two.map(async b => { const i = new Image(); i.src = 'data:image/png;base64,' + b; await i.decode(); const c = document.createElement('canvas'); c.width = 1280; c.height = 720; const g = c.getContext('2d'); g.drawImage(i, 0, 0); return g.getImageData(400, 200, 480, 320).data; }));
      return px[0].reduce((s, v, i) => s + Math.abs(v - px[1][i]), 0) / px[0].length;
    }, [own, ours]);
    t.ok(diff < 3, 'colours differ by ' + diff.toFixed(1) + ' of 255');
  } },
  { name: 'The builder window opens, draws in 3D and places a drawing', async run(t) {
    await t.open('assembly', { asLast: '', asFit: 'grid' });
    await t.p.click('#asOpen');
    const b = await t.find('assembly.html');
    await b.click('#asMode [data-v="edit"]'); await b.selectOption('#asStarts', '1');
    await b.click('#asLook [data-v="solid"]'); await b.waitForSelector('#asScene canvas', { timeout: 30000 }); await t.wait(4000);
    t.eq(await b.locator('#asNo3d').count(), 0, '3D opens');
    await b.screenshot({ path: path.join(t.OUT, 'builder-3d.png') });
    await t.p.evaluate(() => { document.getElementById('toast').textContent = ''; });
    await b.click('#asPlace');
    await t.p.waitForFunction(() => /assembly/.test(document.getElementById('toast').textContent), null, { timeout: 60000 });
    const names = t.ppt('shapes').map(s => s.name);
    t.ok(names.includes('Assembly drawing') && names.includes('Assembly callouts'), 'drawing and callouts on the slide: ' + names);
  } }
];
