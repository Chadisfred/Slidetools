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
    name: 'an SVG picture, which PowerPoint calls a Graphic, is cropped too',
    async run(t) {
      const p = await open(t);
      await p.evaluate(() => { __m.byId('pic').type = 'Graphic'; });
      await select(p, ['pic']);
      await click(p, '#fit');
      const a = await written(p, 'Photo');
      t.ok(Math.abs(a.ratio - 2) < 0.03, 'the whole picture keeps 2:1: ' + a.ratio);
    }
  },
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
      t.eq(await toast(p), 'Fitted 3 shapes. Cropped 2 pictures to fit. Crop position in Images moves what shows.', 'message');
      t.budget('Fit 3 shapes with 2 pictures: slide exports', c.exports, 1);
      t.budget('Fit 3 shapes with 2 pictures: slides inserted', c.inserts, 1);
    }
  },
  {
    name: 'fitted pictures keep their focus, their hand crop and their selection',
    async run(t) {
      const p = await open(t);
      const r = await p.evaluate(async () => {
        const R = ST.rebuild, out = {}, r3 = v => Math.round(v * 1000) / 1000;
        const parse = async () => { const f = await ST.zip.readZip(ST.zip.b64ToBytes(__fixture), n => /\.(xml|rels)$/.test(n) ? true : 'raw'), s = f.filter(x => /slides\/slide1\.xml$/.test(x.name))[0]; return { f, s, doc: new DOMParser().parseFromString(s.text, 'application/xml') }; };
        const crop = async i => { const k = R.readCrop((await parse()).doc.getElementsByTagNameNS(R.NS_P, 'pic')[i]); return [k.l, k.t, k.r, k.b].map(r3); };
        // Fits one picture to a frame. The stand in keeps the old frame after a swap, so it is set here
        const fit = async (id, i, f) => {
          const s = __m.byId(id), box = { left: f[0], top: f[1], width: f[2], height: f[3] };
          await PowerPoint.run(c => ST.crop.place(c, [s], b => Object.assign(b[0], box), 'Fitted', ''));
          Object.assign(s, box);
          return crop(i);
        };
        const tall = [700, 20, 50, 100], wide = [20, 400, 400, 100], own = [300, 300, 100, 50];
        out.centre = [await fit('pic', 0, tall), await fit('pic', 0, wide), await fit('pic', 0, own)];
        // Moved to the top by hand while wide: still at the top after a trip to another grid
        await fit('pic', 0, wide);
        const x = await parse(), el = x.doc.getElementsByTagNameNS(R.NS_P, 'pic')[0], src = R.kid(R.kid(el, R.NS_P, 'blipFill'), R.NS_A, 'srcRect');
        src.removeAttribute('t'); src.setAttribute('b', '50000');
        x.s.bytes = new TextEncoder().encode(new XMLSerializer().serializeToString(x.doc)); __fixture = R.bytesToB64(R.writeZip(x.f));
        out.moved = [await fit('pic', 0, tall), await fit('pic', 0, wide)];
        // Clicked while only the sides are trimmed: the next grid trims from the bottom
        await fit('pic', 0, wide); await fit('pic', 0, tall);
        __m.byId('pic').left = 700; __m.sel = ['pic']; ST.openTool('images'); ST.refreshSelection(); await new Promise(d => setTimeout(d, 300));
        const at = i => new Promise(d => { document.querySelectorAll('#imgPos button')[i].click(); setTimeout(d, 400); });
        out.clicked = [await crop(0)]; await at(7); await at(3);
        out.clicked.push(await crop(0), await fit('pic', 0, wide), await fit('pic', 0, tall));
        // Frames whose crops round awkwardly still lead back to the whole picture
        await fit('pic', 0, own); let lost = 0;
        for (const f of [[0, 0, 70, 170], [0, 0, 330, 47], [0, 0, 123, 170], [0, 0, 900, 47], [0, 0, 77, 191]]) { await fit('pic', 0, f); if ((await fit('pic', 0, own)).some(v => v > 0.001)) lost++; }
        out.lost = lost;
        // Crop position, on a picture a quarter cropped each side: trimmed inside what shows
        ST.state.imgPos = 3;
        out.hand = [await fit('pic2', 1, tall), await fit('pic2', 1, wide), await fit('pic2', 1, own)];
        // Selected again on the new copy, unless another shape has the name
        __m.slides[0].shapes.items = __m.shapes;
        const add = __m.slides.splice; __m.slides.splice = function (i, n, s) { s.shapes.items = __m.shapes; return add.call(this, i, n, s); };
        __m.selectedAfter = null; await fit('pic', 0, tall); out.selected = __m.selectedAfter;
        __m.byId('rect').name = 'Photo'; __m.selectedAfter = null; await fit('pic', 0, wide); out.shared = __m.selectedAfter;
        return out;
      });
      t.eq(r.centre, [[0.375, 0, 0.375, 0], [0, 0.25, 0, 0.25], [0, 0, 0, 0]], 'tall, wide, own shape');
      t.eq(r.moved, [[0.375, 0, 0.375, 0], [0, 0, 0, 0.5]], 'a crop moved to the top stays there');
      t.eq(r.clicked, [[0.375, 0, 0.375, 0], [0, 0, 0.75, 0], [0, 0.5, 0, 0], [0, 0, 0.75, 0]], 'a click counts on the next grid too');
      t.eq(r.lost, 0, 'round trips that zoomed in');
      t.eq(r.hand, [[0.25, 0, 0.625, 0], [0.25, 0.25, 0.25, 0.25], [0.25, 0, 0.25, 0]], 'the hand crop never opens up');
      t.eq([r.selected, r.shared], [['pic'], null], 'selected again only when the name is clear');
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
      t.eq(await toast(p), 'Snapped 1 shape to the grid cells. Cropped 1 picture to fit. Crop position in Images moves what shows.', 'message');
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
  },
  {
    name: 'pictures that trade places each keep their own picture',
    async run(t) {
      const p = await open(t);
      // Both named Photo. The first only moves, onto the second's spot. The second is cropped
      await p.evaluate(async () => {
        const f = await ST.zip.readZip(ST.zip.b64ToBytes(__fixture), n => /\.(xml|rels)$/.test(n) ? true : 'raw'), s = f.filter(x => /slides\/slide1\.xml$/.test(x.name))[0];
        s.bytes = new TextEncoder().encode(s.text.replace('name="Cropped photo"', 'name="Photo"'));
        __fixture = ST.rebuild.bytesToB64(ST.rebuild.writeZip(f));
        const a = __m.byId('pic'), b = __m.byId('pic2'); b.name = 'Photo';
        await PowerPoint.run(c => ST.crop.place(c, [a, b], x => { x[0].top = 300; Object.assign(x[1], { top: 100, width: 100 }); }, 'Fitted', ''));
      });
      const boxes = await p.evaluate(async () => {
        const f = await ST.zip.readZip(ST.zip.b64ToBytes(__fixture), n => /slides\/slide1\.xml$/.test(n)), R = ST.rebuild;
        const doc = new DOMParser().parseFromString(f.filter(x => x.text)[0].text, 'application/xml');
        return Array.from(doc.getElementsByTagNameNS(R.NS_P, 'pic')).map(e => { const b = R.readBox(e); return [b.top, b.width]; });
      });
      t.eq(boxes, [[300, 200], [100, 100]], 'top and width of each');
      t.eq(await toast(p), 'Fitted 2 shapes. Cropped 1 picture to fit. Crop position in Images moves what shows.', 'message');
    }
  },
  {
    name: 'a picture that cannot be cropped, or a refused change, is reported truthfully',
    async run(t) {
      const p = await open(t);
      const cell = (await cells(p))[0];
      // Not among the slide's own pictures, as when it is inside a group
      await p.evaluate(() => { Object.assign(__m.byId('pic'), { name: 'Grouped', id: 'pic', left: 11, top: 12 }); });
      await select(p, ['pic']);
      await click(p, '#fit');
      const s = await shape(p, 'pic');
      t.ok(s[0] === cell[0] && s[1] === cell[1] && Math.abs(s[2] / s[3] - 2) < 0.001, 'still goes to its cell, in proportion: ' + s);
      t.eq(await toast(p), "Fitted 1 shape. 1 picture kept its proportions. Couldn't crop Grouped. If it's in a group, ungroup it first.", 'message');
      const q = await open(t, { cropPictures: false });
      await q.evaluate(() => {
        const run = PowerPoint.run; let n = 0;
        PowerPoint.run = task => run.call(PowerPoint, c => { const sync = c.sync; c.sync = () => __refuse && ++n === 3 ? Promise.reject(Object.assign(new Error('no'), { code: 'GeneralException' })) : sync.call(c); return task(c); });
        window.__refuse = false;
      });
      await select(q, ['pic']);
      await q.evaluate(() => { window.__refuse = true; });
      await click(q, '#fit');
      t.ok(/^Couldn't crop the pictures/.test(await toast(q)), 'a refused change is not called fitted: ' + await toast(q));
    }
  },
  {
    name: 'a picture with the same name elsewhere, and blank padding, are fitted on their own terms',
    async run(t) {
      const p = await open(t);
      const r = await p.evaluate(async () => {
        const R = ST.rebuild;
        const parse = async () => { const f = (await ST.zip.readZip(ST.zip.b64ToBytes(__fixture), n => /\.(xml|rels)$/.test(n) ? true : 'raw')).map(x => x.raw ? x : { name: x.name, text: x.text }); return { f, get: n => f.filter(x => n.test(x.name))[0] }; };
        const pack = z => { __fixture = R.bytesToB64(R.writeZip(z.f.map(x => x.raw ? x : { name: x.name, bytes: new TextEncoder().encode(x.text) }))); };
        const fit = async f => {
          const s = __m.byId('pic'), box = { left: 0, top: 0, width: f[0], height: f[1] };
          await PowerPoint.run(c => ST.crop.place(c, [s], b => Object.assign(b[0], box), 'Fitted', '')); Object.assign(s, box);
          const k = R.readCrop(new DOMParser().parseFromString((await parse()).get(/slides\/slide1\.xml$/).text, 'application/xml').getElementsByTagNameNS(R.NS_P, 'pic')[0]);
          return [k.l, k.t, k.r, k.b].map(v => Math.round(v * 1000) / 1000);
        };
        // The first picture in the slide with this crop, and an image file of its own
        const set = async (crop, w, h, bytes) => {
          const z = await parse(), s = z.get(/slides\/slide1\.xml$/), rels = z.get(/slides\/_rels\/slide1\.xml\.rels$/);
          s.text = s.text.replace(/(name="Photo".*?<a:blip[^>]*\/>)(<a:srcRect[^>]*\/>)?/, '$1<a:srcRect ' + crop + '/>');
          rels.text = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="' + R.NS_R_DOC + '/image" Target="../media/image1.png"/></Relationships>';
          const i = z.f.findIndex(x => /media\/image1\.png$/.test(x.name)); z.f[i] = { name: z.f[i].name, raw: false, text: bytes };
          pack(z); Object.assign(__m.byId('pic'), { width: w, height: h });
        };
        const out = {};
        await set('', 200, 100, 'one'); await fit([100, 100]);
        await set('l="40000" r="10000"', 100, 100, 'two'); out.other = await fit([200, 100]);
        await set('t="-50000" b="-50000"', 100, 100, 'three'); out.padded = await fit([50, 100]);
        return out;
      });
      t.eq(r.other, [0.4, 0.25, 0.1, 0.25], 'its own hand crop is kept');
      t.eq(r.padded, [0.375, 0, 0.375, 0], 'the blank bands go');
    }
  }
];
