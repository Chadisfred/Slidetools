// Pictures keep their proportions: Fit selection and Snap crop them the way Size does, or keep
// them in proportion when Crop pictures to fit is off. Photo is a 200 x 100 pt picture with no
// crop. Cropped photo is 200 x 100 pt with a quarter cut off each side, so 400 x 100 pt whole.
const open = (t, state) => t.open({ deck: 'picture', panels: { v: 3, open: 'layout', pinned: { snap: true }, noAutoOpen: true, levels: { layout: 3, snap: 2, resize: 3 } } })
  .then(async p => { await p.evaluate(s => { Object.assign(ST.state, s); ST.changed(); }, state || {}); return p; });
const select = (p, ids) => p.evaluate(ids => { __m.sel = ids; ST.refreshSelection(); }, ids).then(() => p.waitForTimeout(300));
const click = (p, id) => p.click(id).then(() => p.waitForTimeout(700));
const toast = p => p.evaluate(() => (document.querySelector('.toast') || {}).textContent);
const shape = (p, id) => p.evaluate(id => { const s = __m.byId(id); return [s.left, s.top, s.width, s.height].map(v => Math.round(v * 100) / 100); }, id);
// A picture as written to the slide: its frame, its crop, and the size of the whole picture
const written = (p, name) => p.evaluate(async name => {
  const R = ST.rebuild, files = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide1\.xml$/.test(n));
  const doc = new DOMParser().parseFromString(files.filter(f => f.text)[0].text, 'application/xml');
  const el = Array.from(doc.getElementsByTagNameNS(R.NS_P, 'pic')).filter(e => R.cNvPr(e).getAttribute('name') === name)[0];
  const b = R.readBox(el), c = R.readCrop(el) || { l: 0, t: 0, r: 0, b: 0 }, r = v => Math.round(v * 100) / 100;
  return { box: [b.left, b.top, b.width, b.height].map(r), crop: [c.l, c.t, c.r, c.b].map(r), ratio: r((b.width / (1 - c.l - c.r)) / (b.height / (1 - c.t - c.b))) };
}, name);
// Fit's cells in points, in reading order
const cells = p => p.evaluate(() => {
  const g = ST.calculate(), out = []; let y = g.top;
  g.heights.forEach(h => { let x = g.left; g.widths.forEach(w => { out.push([x, y, w, h].map(v => Math.round(v * 7200) / 100)); x += w + g.gapH; }); y += h + g.gapV; });
  return out;
});

module.exports = [
  {
    name: 'Fit selection crops pictures and never stretches them',
    async run(t) {
      const p = await open(t);
      const cell = await cells(p);
      await select(p, ['rect', 'pic', 'pic2']);
      const c = await t.count(p, () => click(p, '#fit'), 300);
      t.eq(await shape(p, 'rect'), cell[0], 'a plain shape still fills its cell');
      const a = await written(p, 'Photo'), b = await written(p, 'Cropped photo');
      t.eq([a.box, b.box], [cell[1], cell[2]], 'the pictures fill their cells');
      t.ok(Math.abs(a.ratio - 2) < 0.03 && Math.abs(b.ratio - 4) < 0.06, 'whole pictures keep 2:1 and 4:1: ' + a.ratio + ', ' + b.ratio);
      t.ok(a.crop[1] === 0 && a.crop[3] === 0 && a.crop[0] > 0 && Math.abs(a.crop[0] - a.crop[2]) < 0.02, 'full height shows, sides trimmed evenly: ' + a.crop);
      t.eq(await toast(p), 'Fitted 3 shapes. Cropped 2 pictures to fit.', 'message');
      t.budget('Fit 3 shapes with 2 pictures: slide exports', c.exports, 1);
      t.budget('Fit 3 shapes with 2 pictures: slides inserted', c.inserts, 1);
    }
  },
  {
    name: 'a picture fitted again shows as much as the new cell allows',
    async run(t) {
      const p = await open(t);
      const r = await p.evaluate(async () => {
        const out = [];
        // Tall, then wide, then back to its own shape, far from where it started
        for (const f of [[700, 20, 50, 100], [20, 400, 400, 100], [300, 300, 100, 50]]) {
          const s = __m.byId('pic');
          await PowerPoint.run(c => ST.crop.place(c, [s], b => { b[0].left = f[0]; b[0].top = f[1]; b[0].width = f[2]; b[0].height = f[3]; }, 'Fitted', ''));
          [s.left, s.top, s.width, s.height] = f; // the stand in keeps the old frame after a swap
          const files = await ST.zip.readZip(ST.zip.b64ToBytes(__fixture), n => /slides\/slide1\.xml$/.test(n));
          const doc = new DOMParser().parseFromString(files.filter(x => x.text)[0].text, 'application/xml');
          const k = ST.rebuild.readCrop(doc.getElementsByTagNameNS(ST.rebuild.NS_P, 'pic')[0]) || { l: 0, t: 0, r: 0, b: 0 };
          out.push([k.l, k.t, k.r, k.b].map(v => Math.round(v * 1000) / 1000));
        }
        return out;
      });
      t.eq(r, [[0.375, 0, 0.375, 0], [0, 0.25, 0, 0.25], [0, 0, 0, 0]], 'crops');
    }
  },
  {
    name: 'Snap crops pictures it resizes and only moves the others',
    async run(t) {
      const p = await open(t, { arrSnap: 'cells', arrSnapResize: true });
      const cell = await cells(p);
      await select(p, ['pic']);
      await click(p, '#arrSnap');
      const a = await written(p, 'Photo');
      t.ok(cell.some(c => c[0] === a.box[0] && c[1] === a.box[1]), 'on a cell corner: ' + a.box);
      t.ok(Math.abs(a.ratio - 2) < 0.03, 'not stretched: ' + a.ratio);
      t.eq(await toast(p), 'Snapped 1 shape to the grid cells. Cropped 1 picture to fit.', 'message');
      const q = await open(t, { arrSnap: 'fine', arrSnapEdges: false });
      await select(q, ['pic']);
      const c = await t.count(q, () => click(q, '#arrSnap'), 300);
      t.eq((await shape(q, 'pic')).slice(2), [200, 100], 'moving keeps the size');
      t.budget('Snap that only moves a picture: slide exports', c.exports, 0);
    }
  },
  {
    name: 'with cropping off or declined pictures stay in proportion inside the cell',
    async run(t) {
      const inside = (s, c) => s[0] === c[0] && s[1] === c[1] && s[2] <= c[2] + 0.01 && s[3] <= c[3] + 0.01 && Math.abs(s[2] / s[3] - 2) < 0.001;
      const p = await open(t, { cropPictures: false });
      const cell = await cells(p);
      await select(p, ['pic']);
      const c = await t.count(p, () => click(p, '#fit'), 300);
      t.ok(inside(await shape(p, 'pic'), cell[0]), 'off: ' + await shape(p, 'pic'));
      t.budget('Fit with cropping off: slide exports', c.exports, 0);
      t.eq(await toast(p), 'Fitted 1 shape. 1 picture kept its proportions.', 'message');
      const q = await open(t);
      await q.evaluate(() => ST.resetSwapConfirm());
      await select(q, ['pic']);
      await click(q, '#fit'); await click(q, '#swapCancel');
      t.ok(inside(await shape(q, 'pic'), cell[0]), 'declined: ' + await shape(q, 'pic'));
    }
  },
  {
    name: 'a picture turned a quarter turn fills the cell you see',
    async run(t) {
      const p = await open(t);
      const cell = (await cells(p))[0];
      await p.evaluate(() => { __m.byId('pic').rotation = 90; });
      await select(p, ['pic']);
      await click(p, '#fit');
      const a = await written(p, 'Photo'), b = a.box;
      const seen = [b[0] + b[2] / 2 - b[3] / 2, b[1] + b[3] / 2 - b[2] / 2, b[3], b[2]];
      t.ok(seen.every((v, i) => Math.abs(v - cell[i]) < 0.02), 'seen box ' + seen + ' in cell ' + cell);
      t.ok(Math.abs(a.ratio - 2) < 0.03, 'not stretched: ' + a.ratio);
    }
  },
  {
    name: 'Size still crops from the reference point at the same scale',
    async run(t) {
      const p = await open(t, { anchor: 0 });
      await p.evaluate(() => ST.openTool('resize'));
      await select(p, ['pic']);
      await p.fill('#resW', '100pt'); await p.press('#resW', 'Enter'); await p.waitForTimeout(700);
      const a = await written(p, 'Photo');
      t.eq([a.box, a.crop], [[100, 100, 100, 100], [0, 0, 0.5, 0]], 'the left half shows');
      t.eq(await toast(p), 'Cropped 1 picture to fit.', 'message');
    }
  }
];
