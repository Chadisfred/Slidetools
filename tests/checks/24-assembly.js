// Assembly: the drawing code draws walls, floors and roofs in section and plan, mirrors walls and adds break
// lines, the fit keeps callout text at the chosen size, and placing puts one picture (SVG with a PNG copy) and
// a group of native callouts on the slide.
const STATE = (p, A, o) => p.evaluate(([A, o]) => {
  var L = ST.assemblyLib, S = L.settle(A);
  return Object.assign({ type: L.typeOf(S), view: 'section', labels: 'text', units: 'both', side: 'right', sel: -1, layers: L.build(S) }, o || {});
}, [A, o]);
const slideXml = p => p.evaluate(async () => {
  var f = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/(_rels\/)?slide\d+\.xml(\.rels)?$|media\//.test(n));
  var x = f.filter(e => /slides\/slide\d+\.xml$/.test(e.name))[0].text, rels = f.filter(e => /\.rels$/.test(e.name))[0].text;
  return { x: x, rels: rels, media: f.filter(e => /media\/slidetools/.test(e.name)).map(e => e.name.split('.').pop()).sort() };
});

module.exports = [
  {
    name: 'Assembly drawings: section, plan, numbers, mirror and break lines',
    async run(t) {
      const p = await t.open();
      const wall = await STATE(p, { kind: 'ext' });
      const r = await p.evaluate(st => {
        var A = ST.assembly, d = o => A.draw(Object.assign({}, st, o), false), parts = o => { d(o); return A.draw.parts; };
        var plan = d({ view: 'plan' }), right = parts({}), left = parts({ side: 'left' });
        return {
          svg: /^<svg [^>]*viewBox/.test(d({})),
          labels: right.labels.length, leaders: right.leaders.length,
          studs: (plan.match(/<path d="M[^"]*"[^>]*stroke-width="0.3"/g) || []).length > 20,
          mirrored: right.labels[0].x > right.body[2] && left.labels[0].x + left.labels[0].w < left.body[0],
          numbers: parts({ labels: 'numbers' }).circles.length,
          key: !!parts({ labels: 'numbers' }).legend,
          breaks: d({ brk: true }).length > d({}).length,
          mm: /\(\d+mm\)/.test(d({ units: 'both' })) && !/\(\d+mm\)/.test(d({ units: 'in' }))
        };
      }, wall);
      t.eq(r, { svg: true, labels: 9, leaders: 9, studs: true, mirrored: true, numbers: 9, key: true, breaks: true, mm: true }, 'an exterior wall in each mode');
      const kinds = await p.evaluate(() => {
        var L = ST.assemblyLib, out = {};
        [['int', { kind: 'int' }], ['floor', { kind: 'floor', floor: 'units' }], ['slab', { kind: 'floor', floor: 'slab' }], ['roof', { kind: 'roof' }]].forEach(function (k) {
          var S = L.settle(k[1]), st = { type: L.typeOf(S), view: 'section', labels: 'text', units: 'both', sel: -1, layers: L.build(S) };
          ST.assembly.draw(st, false); out[k[0]] = ST.assembly.draw.parts.labels.length > 2;
        });
        return out;
      });
      t.eq(kinds, { int: true, floor: true, slab: true, roof: true }, 'interior wall, floor, slab and roof all draw with labels');
    }
  },
  {
    name: 'Assembly fit keeps callout text at the chosen size',
    async run(t) {
      const p = await t.open();
      const st = await STATE(p, { kind: 'ext' }, { view: 'plan' });
      const r = await p.evaluate(st => [12, 14, 18].map(pt => {
        var f = ST.assembly.fit(st, 888, 468, pt);
        return { pt: Math.round(ST.assembly.FS * f.ks * f.k * 100) / 100, fits: f.w <= 888.5 && f.h <= 468.5 };
      }), st);
      t.eq(r, [{ pt: 12, fits: true }, { pt: 14, fits: true }, { pt: 18, fits: true }], 'text in points, drawing inside the box');
    }
  },
  {
    name: 'Placing an assembly adds a picture and a group of native callouts',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'assembly', noAutoOpen: true } });
      const st = await STATE(p, { kind: 'ext' });
      const c = await t.count(p, async () => { await p.evaluate(st => ST._assembly.place(st), st); await p.waitForTimeout(800); });
      const r = await slideXml(p);
      t.eq({
        picture: /<p:pic[^]*name="Assembly drawing"[^]*<asvg:svgBlip/.test(r.x),
        group: (r.x.match(/name="Assembly callouts"/g) || []).length,
        labels: (r.x.match(/name="Label \d+"/g) || []).length,
        leaders: (r.x.match(/name="Leader \d+"/g) || []).length,
        arrows: (r.x.match(/<a:tailEnd type="triangle"/g) || []).length,
        arial: /<a:latin typeface="Arial"\/>/.test(r.x),
        media: r.media
      }, { picture: true, group: 1, labels: 9, leaders: 9, arrows: 9, arial: true, media: ['png', 'svg'] }, 'one picture, one callout group');
      t.budget('place an assembly: slide exports', c.exports, 1);
      t.budget('place an assembly: inserts', c.inserts, 1);

      const num = await STATE(p, { kind: 'floor', floor: 'exposed' }, { labels: 'numbers' });
      await p.evaluate(st => ST._assembly.place(st), num); await p.waitForTimeout(800);
      const n = await slideXml(p);
      t.eq({ circles: (n.x.match(/name="Callout \d+"[^]*?prst="ellipse"/g) || []).length > 0, key: /name="Key"/.test(n.x), open: /<a:tailEnd type="arrow"/.test(n.x) },
        { circles: true, key: true, open: true }, 'numbered callouts: circles, open arrows and a key');
      t.eq(await p.evaluate(() => document.getElementById('asStatus').textContent.length > 0), true, 'status line');
    }
  }
];
