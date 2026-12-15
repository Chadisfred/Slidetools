// Picture resolution: pictures placed with Images (and Image fade) that have far more pixels
// than their frame can show are made smaller to the Resolution setting, and marked so
// PowerPoint may compress them on save, as it marks pictures it inserts itself.

// Makes a w x h JPEG file in the page
const MAKE_JPEG = ([w, h]) => new Promise(res => {
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const g = c.getContext('2d'); g.fillStyle = '#3a6'; g.fillRect(0, 0, w, h); g.fillStyle = '#c33'; g.fillRect(0, 0, w / 2, h / 2);
  c.toBlob(b => { window.__pic = new File([b], 'photo.jpg', { type: 'image/jpeg' }); res(b.size); }, 'image/jpeg', 0.9);
});
// Pixel size from a JPEG's frame header
const JPEG_SIZE = (b) => {
  for (let i = 2; i < b.length - 9;) {
    if (b[i] !== 0xFF) { i++; continue; }
    const m = b[i + 1];
    if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return [(b[i + 7] << 8) | b[i + 8], (b[i + 5] << 8) | b[i + 6]];
    i += 2 + ((b[i + 2] << 8) | b[i + 3]);
  }
  return null;
};

// A 400 x 300 CMYK JPEG, as print work is often saved
const CMYK_B64 = require('fs').readFileSync(require('path').join(__dirname, '../fixtures/cmyk.b64'), 'utf8').trim();

module.exports = [
  {
    name: 'huge pictures are made smaller to the resolution setting, and others are kept',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'images', noAutoOpen: true, levels: { images: 2 } } });
      await p.evaluate(MAKE_JPEG, [4000, 3000]);
      const r = await p.evaluate(async () => {
        const I = ST.picture, im = await I.imageOf(window.__pic), out = {};
        out.factor = [I.capFactor(4000, 3000, [{ w: 2, h: 1 }], 330), I.capFactor(4000, 3000, [{ w: 10, h: 8 }], 330), I.capFactor(4000, 3000, [{ w: 2, h: 1 }], 0)];
        ST.state.imgPpi = '330';
        const a = await I.capped(im, [{ w: 2, h: 1 }]);
        out.a = { w: a.w, h: a.h, ext: a.ext, shrunk: !!a.shrunk, smaller: a.bytes.length < im.bytes.length };
        out.two = (await I.capped(im, [{ w: 1, h: 1 }, { w: 4, h: 3 }])).w;
        ST.state.imgPpi = 'full';
        out.full = (await I.capped(im, [{ w: 2, h: 1 }])) === im;
        ST.state.imgPpi = '220';
        out.low = (await I.capped(im, [{ w: 2, h: 1 }])).w;
        out.text = I.shrunkText(a);
        return out;
      });
      t.eq(r.factor.map(f => Math.round(f * 1000) / 1000), [0.165, 1, 1], 'shrink factor: 330 ppi in a 2 x 1 in frame, enough pixels already, and no limit');
      t.eq(r.a, { w: 660, h: 495, ext: 'jpeg', shrunk: true, smaller: true }, '4000 x 3000 photo in a 2 x 1 in frame at 330 ppi');
      t.eq(r.two, 1320, 'several frames: sized for the one that needs the most pixels');
      t.ok(r.full, 'Full keeps the picture as it is');
      t.eq(r.low, 440, '220 ppi');
      t.ok(/4000 x 3000/.test(r.text) && /330 ppi/.test(r.text), 'the toast says what changed: ' + r.text);
    }
  },
  {
    name: 'placing a huge picture puts the smaller copy in the slide, marked for compression',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'images', noAutoOpen: true, levels: { images: 2 } } });
      await p.evaluate(MAKE_JPEG, [4000, 3000]);
      await p.click('#imgPpi [data-v="330"]');
      await p.evaluate(() => { __m.sel = ['rect']; ST.refreshSelection(); }); await p.waitForTimeout(300);
      const c = await t.count(p, async () => {
        await p.evaluate(() => ST._images.place(window.__pic));
        await p.waitForFunction(() => /Placed the picture|Couldn't/.test(document.getElementById('toast').textContent), null, { timeout: 5000 });
      });
      const r = await p.evaluate(async () => {
        const files = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide\d+\.xml$/.test(n) ? true : /media\/slidetools/.test(n) ? 'raw' : false);
        const x = files.filter(f => /slide\d+\.xml$/.test(f.name))[0].text, m = files.filter(f => /media/.test(f.name))[0];
        return { toast: document.getElementById('toast').textContent, dpi: /useLocalDpi[^>]*val="0"/.test(x), media: m && Array.from(m.bytes || []), name: m && m.name, saved: ST.state.imgPpi };
      });
      t.ok(/made smaller/.test(r.toast), 'toast: ' + r.toast);
      t.eq(r.media ? JPEG_SIZE(r.media) : null, [660, 495], 'the slide holds the 660 x 495 copy (' + r.name + ')');
      t.ok(r.dpi, 'the picture lets PowerPoint compress it on save');
      t.eq(r.saved, '330', 'resolution setting saved');
      t.budget('place a huge picture: slide exports', c.exports, 1);
      t.budget('place a huge picture: inserts', c.inserts, 1);
    }
  },
  {
    name: 'CMYK photos are kept as they are, since a smaller copy would wash out their colours',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'images', noAutoOpen: true, levels: { images: 2 } } });
      await p.evaluate(MAKE_JPEG, [4000, 3000]);
      const r = await p.evaluate(async (b64) => {
        const I = ST.picture, bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
        const cm = await I.imageOf(new File([bytes], 'print.jpg', { type: 'image/jpeg' })), rgb = await I.imageOf(window.__pic);
        ST.state.imgPpi = '330';
        const a = await I.capped(cm, [{ w: 0.2, h: 0.15 }]);
        const b = await I.capped(rgb, [{ w: 2, h: 1 }]);
        return { flags: [cm.cmyk, rgb.cmyk], size: [a.w, a.h], same: a.bytes === cm.bytes, shrunk: !!a.shrunk, text: I.shrunkText(a), rgbShrunk: !!b.shrunk };
      }, CMYK_B64);
      t.eq(r.flags, [true, false], 'a CMYK JPEG is told apart from an RGB one');
      t.eq(r.size, [400, 300], 'the CMYK picture keeps its size');
      t.ok(r.same && !r.shrunk, 'the CMYK picture keeps its own bytes');
      t.ok(/CMYK/.test(r.text), 'the toast says why: ' + r.text);
      t.ok(r.rgbShrunk, 'RGB photos are still made smaller');
    }
  }
];
