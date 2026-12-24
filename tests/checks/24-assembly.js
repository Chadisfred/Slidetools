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
  var svg = f.filter(e => /media\/slidetools[^/]*\.svg$/.test(e.name))[0];
  return { x: x, rels: rels, svg: svg ? new TextDecoder().decode(svg.bytes || new Uint8Array()) || svg.text || '' : '', media: f.filter(e => /media\/slidetools/.test(e.name)).map(e => e.name.split('.').pop()).sort() };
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
          studs3: (d({ view: 'plan', studs: 2 }).match(/<path d="M[^"]*"[^>]*stroke-width="0.3"/g) || []).length < (plan.match(/<path d="M[^"]*"[^>]*stroke-width="0.3"/g) || []).length,
          mm: /\(\d+mm\)/.test(d({ units: 'both' })) && !/\(\d+mm\)/.test(d({ units: 'in' }))
        };
      }, wall);
      t.eq(r, { svg: true, labels: 9, leaders: 9, studs: true, mirrored: true, numbers: 9, key: true, breaks: true, studs3: true, mm: true }, 'an exterior wall in each mode');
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
      const d = await p.evaluate(st => {
        var f = ST.assembly.fit(Object.assign({}, st, { out: 'drawing' }), 888, 468, 14), g = ST.assembly.fit(Object.assign({}, st, { out: 'drawing' }), 444, 234, 14);
        return { scales: Math.abs(f.pt / g.pt - 2) < 0.01, fits: f.w <= 888.5 && f.h <= 468.5 };
      }, st);
      t.eq(d, { scales: true, fits: true }, 'detail layout: text scales with the drawing');
    }
  },
  {
    name: 'Placing an assembly adds a picture and a group of native callouts',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 3, open: 'assembly', noAutoOpen: true } });
      const st = await STATE(p, { kind: 'ext' });
      const c = await t.count(p, async () => { await p.evaluate(st => ST._assembly.place(st), st); await p.waitForTimeout(800); });
      const r = await slideXml(p);
      t.eq({
        picture: /<p:pic[^]*name="Assembly drawing"[^]*<asvg:svgBlip/.test(r.x),
        group: (r.x.match(/name="Assembly callouts"/g) || []).length,
        labels: (r.x.match(/name="Label \d+"/g) || []).length,
        leaders: (r.x.match(/name="Leader \d+"/g) || []).length,
        arrows: (r.x.match(/<a:tailEnd type="triangle"/g) || []).length,
        themeFont: /<a:latin typeface="\+mn-lt"\/>/.test(r.x) && !/typeface="Arial"/.test(r.x),
        plain: r.svg.length > 1000 && !/clip-path|clipPath|<pattern|url\(#/.test(r.svg),
        media: r.media
      }, { picture: true, group: 1, labels: 9, leaders: 9, arrows: 9, themeFont: true, plain: true, media: ['png', 'svg'] }, 'one picture, one callout group');
      // One export reads the theme's body font (kept for later placements with the same master), one edits the slide
      t.budget('place an assembly: slide exports', c.exports, 2);
      t.budget('place an assembly: inserts', c.inserts, 1);

      const num = await STATE(p, { kind: 'floor', floor: 'exposed' }, { labels: 'numbers' });
      await p.evaluate(st => ST._assembly.place(st), num); await p.waitForTimeout(800);
      const n = await slideXml(p);
      t.eq({ circles: (n.x.match(/name="Callout \d+"[^]*?prst="ellipse"/g) || []).length > 0, key: /name="Key"/.test(n.x), open: /<a:tailEnd type="arrow"/.test(n.x) },
        { circles: true, key: true, open: true }, 'numbered callouts: circles, open arrows and a key');
      t.eq(await p.evaluate(() => document.getElementById('asStatus').textContent.length > 0), true, 'status line');
    }
  },
  {
    name: 'Assembly drawing on a slide has no clipping paths or patterns, and looks the same',
    async run(t) {
      const p = await t.open();
      const st = await STATE(p, { kind: 'ext', clad: 'brick' }, { brk: true });
      const r = await p.evaluate(async st => {
        var a = ST.assembly.fit(st, 888, 468, 14).parts.svg, b = ST.assembly.flatten(a);
        var img = s => new Promise(r => { var i = new Image(); i.onload = () => r(i); i.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(s); });
        var px = async s => { var c = document.createElement('canvas'); c.width = 300; c.height = 300; var g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, 300, 300); g.drawImage(await img(s.replace(/width="[^"]*" height="[^"]*"/, 'width="300" height="300" preserveAspectRatio="none"')), 0, 0, 300, 300); return g.getImageData(0, 0, 300, 300).data; };
        var x = await px(a), y = await px(b), d = 0;
        for (var i = 0; i < x.length; i += 4) if (Math.abs(x[i] - y[i]) + Math.abs(x[i + 1] - y[i + 1]) + Math.abs(x[i + 2] - y[i + 2]) > 90) d++;
        return { before: /clipPath/.test(a) && /<pattern/.test(a), after: /clip-path|clipPath|<pattern|url\(#/.test(b), same: d / 90000 < 0.03 };
      }, st);
      t.eq(r, { before: true, after: false, same: true }, 'clipped and patterned layers become plain cut paths');
    }
  },
  {
    name: 'Assembly editor: New, interior starters and framing picks',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, blank = L.blank('wall', false);
        var int = L.STARTS.wall.filter(s => s.int).map(s => s.n);
        var ls = L.STARTS.wall.filter(s => s.int)[0].L(), i = ls.findIndex(l => l.fx);
        var picks = L.framePicks(L.frameAnswers(ls[i], 'wall', true)).map(q => q.k);
        L.setFrame(ls, i, 'wall', true, 'size', '2x6');
        var air = ls[i + 1].t;
        L.setFrame(ls, i, 'wall', true, 'mat', 'steel');
        return { blank: blank.length === 1 && !!blank[0].fx, int: int.length, picks: picks.join(','), wood: air, steel: /^3⅝" steel stud framed wall\s@\s16"\so\.c\.$/.test(ls[i].frame), sp: ls[i].fx.sp };
      });
      t.eq(r, { blank: true, int: 2, picks: 'mat,ftype,size,oc', wood: 2.5, steel: true, sp: 16 }, 'framing picked by material, size and spacing');
    }
  },
  {
    name: 'Assembly resilient channel: profiles across the studs in section, a strip with screws in plan',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, S = L.settle({ kind: 'int' }), ls = L.build(S);
        ls.splice(ls.length - 1, 0, L.Ly('rc'));
        var st = { type: 'wall', view: 'section', labels: 'text', units: 'both', sel: -1, side: 'right', interior: true, layers: ls };
        var bold = (ST.assembly.W.heavy * 1.3).toString(), heavy = 'stroke-width="' + ST.assembly.W.heavy + '"/>';
        var sec = ST.assembly.draw(st, false), plan = ST.assembly.draw(Object.assign({}, st, { view: 'plan', studs: 3 }), false);
        ST.assembly.draw(st, false);
        return {
          profile: (sec.match(new RegExp('stroke-width="' + bold + '" stroke-linejoin="miter"', 'g')) || []).length,
          screws: (plan.match(/M[^"]*M[^"]*" fill="none" stroke="#000" stroke-width="0.84"\/>/g) || []).length >= 3 && plan.indexOf(heavy) >= 0,
          label: ST.assembly.draw.parts.labels.some(l => /Resilient channel/.test(l.lines.join(' ')))
        };
      });
      t.eq(r, { profile: 1, screws: true, label: true }, 'one channel in a 24 inch section, a screw at each stud in plan, and its callout');
      const b = await p.evaluate(() => {
        var L = ST.assemblyLib, ls = L.build(L.settle({ kind: 'int' }));
        ls.splice(ls.length - 1, 0, L.Ly('rc'));
        var st = { type: 'wall', labels: 'text', units: 'both', sel: -1, side: 'right', interior: true, layers: ls, studs: 3 };
        var shanks = function (svg) { return (svg.match(/M[^"]*M[^"]*" fill="none" stroke="#000" stroke-width="0.84"\/>/g) || []).length; };
        var noRc = ls.filter(l => l.m !== 'rc');
        return {
          sectionScrew: shanks(ST.assembly.draw(Object.assign({}, st, { view: 'section' }), false)) - shanks(ST.assembly.draw(Object.assign({}, st, { view: 'section', layers: noRc }), false)),
          planScrews: shanks(ST.assembly.draw(Object.assign({}, st, { view: 'plan' }), false)) - shanks(ST.assembly.draw(Object.assign({}, st, { view: 'plan', layers: noRc }), false)),
          off: shanks(ST.assembly.draw(Object.assign({}, st, { view: 'plan', fast: false }), false)) - shanks(ST.assembly.draw(Object.assign({}, st, { view: 'plan', layers: noRc }), false))
        };
      });
      t.eq(b, { sectionScrew: 1, planScrews: 5, off: 0 }, 'the board is screwed to the channel: one screw in section, between the studs in plan (3 studs, 2 bays)');
    }
  },
  {
    name: 'Assembly numbered plan: every arrow lands on the wall, the framing arrow on a stud',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, out = [];
        var A = L.settle({ kind: 'ext', mat: 'steel', size: '6"', oc: '12', cav: 'none', clad: 'steel', ci: 'cavity', cit: '2.5', sheath: 'none', ab: 'wrb', vb: 'poly', fin: '0.5' });
        [2, 3, 4].forEach(n => {
          var st = { type: 'wall', view: 'plan', labels: 'numbers', units: 'both', sel: -1, side: 'right', layers: L.build(A), studs: n, brk: true };
          var fit = ST.assembly.fit(st, 888, 468, 14);
          ST.assembly.draw(Object.assign({}, st, { ks: fit.ks }), false);
          var Lv = (n - 0.5) * 12 * 18;
          out.push(ST.assembly.draw.parts.leaders.every(l => { var y = l.pts[l.pts.length - 1][1]; return y > 0 && y < Lv; }));
        });
        return out;
      });
      t.eq(r, [true, true, true], 'no arrow tip past a cut end with 2, 3 or 4 studs');
    }
  },
  {
    name: 'Assembly thickness entry reads common ways of writing a size',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => ['1 5/8', '1-5/8', '1"-5/8"', '1" - 5/8"', '1 5/8"', '1 5/8 in', '1.625', '1⅝', '1 5 / 8', '41.275mm'].map(x => Math.round(ST.assembly.parseLen(x) * 1000) / 1000));
      t.eq(r, [1.625, 1.625, 1.625, 1.625, 1.625, 1.625, 1.625, 1.625, 1.625, 1.625], 'all read as 1 5/8 inch');
    }
  },
  {
    name: 'Assembly floor section: joists centred, channel along the cut, break Z in the middle',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, ls = [L.Ly('subfl'), L.Ly('jbatt'), L.Ly('rc'), L.Ly('gyp')];
        var st = { type: 'floor', view: 'section', labels: 'num', units: 'both', sel: -1, layers: ls, brk: true };
        var svg = ST.assembly.draw(st, false), heavy = 'stroke-width="' + ST.assembly.W.heavy + '"';
        var boxes = (svg.match(new RegExp('M([\\d.-]+),[\\d.-]+L[^"]*Z" fill="#fff" stroke="#000" ' + heavy, 'g')) || []).map(m => +m.match(/M([\d.-]+)/)[1]);
        var plain = ST.assembly.draw(Object.assign({}, st, { brk: false }), false), vb = plain.match(/viewBox="([^"]+)"/)[1].split(' ').map(Number);
        var bold = 'stroke-width="' + (ST.assembly.W.heavy * 1.3) + '" stroke-linejoin="miter"';
        var gapL = boxes[0] - vb[0], gapR = vb[0] + vb[2] - (boxes[boxes.length - 1] + 1.5 * 18);
        var across = ST.assembly.draw(Object.assign({}, st, { view: 'plan', studs: 2 }), false);
        return { joists: boxes.length, even: Math.abs(gapL - gapR) < 1, profiles: (svg.match(new RegExp(bold, 'g')) || []).length, across: (across.match(new RegExp('Z" fill="#fff" stroke="#000" ' + heavy, 'g')) || []).length };
      });
      t.eq(r, { joists: 3, even: true, profiles: 0, across: 2 }, 'three joists centred in 40 inches, the channel draws as a strip, not cut profiles');
    }
  },
  {
    name: 'Assembly Colour: Illustrator fills on the switch, the PDF look by default',
    async run(t) {
      const p = await t.open({ width: 1175, height: 676 });
      await p.goto(t.base + 'assembly.html');
      await p.waitForSelector('#asShelf details', { state: 'attached' });
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, st = { type: 'wall', labels: 'text', units: 'both', sel: -1, side: 'right', view: 'plan', layers: L.build(L.settle({ kind: 'ext' })) };
        var has = function (svg) { return ['#E1E3C6', '#DDDDC1', '#BCBC83', '#E6CC8D', '#6E6257'].filter(c => svg.indexOf('"' + c + '"') >= 0); };
        return { pdf: has(ST.assembly.draw(st, false)), colour: has(ST.assembly.draw(Object.assign({}, st, { colour: true }), false)), after: has(ST.assembly.draw(st, false)) };
      });
      t.eq(r, { pdf: ['#E1E3C6'], colour: ['#DDDDC1', '#BCBC83', '#E6CC8D', '#6E6257'], after: ['#E1E3C6'] }, 'batt, board, wood and siding take their colours only with the switch on');
      await p.click('#asMode [data-v="edit"]');
      t.eq(await p.evaluate(() => [ST._assemblyDialog.state().colour, document.getElementById('asColour').getAttribute('aria-pressed')]), [undefined, 'false'], 'off by default');
      await p.click('#asColour');
      t.eq(await p.evaluate(() => [ST._assemblyDialog.state().colour, document.getElementById('asColour').getAttribute('aria-pressed'), document.getElementById('asShelf').innerHTML.indexOf('#BCBC83') >= 0]), [true, 'true', true], 'the switch colours the drawing and the shelf swatches');
    }
  },
  {
    name: 'Assembly New: wall type, headings as insert points, insulation fills the cavity',
    async run(t) {
      const p = await t.open({ width: 1175, height: 676 });
      await p.goto(t.base + 'assembly.html');
      await p.waitForSelector('#asShelf details', { state: 'attached' });
      await p.click('#asMode [data-v="edit"]');
      await p.selectOption('#asStarts', '-1');
      const heads = await p.evaluate(() => Array.prototype.map.call(document.querySelectorAll('#asRows .as-sec'), h => h.firstChild.textContent));
      t.eq(heads, ['Exterior', 'Stud cavity', 'Interior'], 'a new wall shows both sides and the cavity');
      await p.click('#asShelf [data-add="sns"]');
      await p.click('#asRows [data-oc="24"]');
      t.eq(await p.evaluate(() => { var l = ST._assemblyDialog.state().layers.filter(x => x.fx)[0]; return [l.fx.sp, /@\s24"/.test(l.frame)]; }), [24, true], 'spacing buttons set the stud spacing');
      await p.keyboard.press('Control+z');
      await p.keyboard.press('Control+z');
      await p.click('#asFast');
      t.eq(await p.evaluate(() => [ST._assemblyDialog.state().fast, document.getElementById('asFast').getAttribute('aria-pressed')]), [false, 'false'], 'Fasteners turns screws off');
      await p.click('#asFast');
      await p.click('#asWall [data-v="int"]');
      await p.click('#asShelf [data-add="sns"]');
      await p.click('#asRows [data-ins="0"]');
      await p.click('#asShelf [data-add="gyp"]');
      const r = await p.evaluate(() => {
        var S = ST._assemblyDialog.state();
        return { interior: S.interior, layers: S.layers.map(l => l.m + ' ' + l.t), framed: !!S.layers[1].fx, heads: Array.prototype.map.call(document.querySelectorAll('#asRows .as-sec'), h => h.firstChild.textContent) };
      });
      t.eq(r, { interior: true, layers: ['gyp 0.5', 'sns 3', 'gap 0.5'], framed: true, heads: ['Side 1', 'Stud cavity', 'Side 2'] }, 'Interior wall: 3 inch Safe\'n\'Sound fills 2x4 studs with the air beside it, gypsum goes on side 1');
    }
  },
  {
    name: 'Assembly builder dialog: settings beside the drawing, labelled groups, keyboard reorder',
    async run(t) {
      const p = await t.open({ width: 1175, height: 676 });
      await p.goto(t.base + 'assembly.html');
      await p.waitForSelector('#asShelf details', { state: 'attached' });
      await p.click('#asMode [data-v="edit"]');
      await p.click('.as-row[data-i="1"] [data-f="text"]');
      await p.keyboard.press('Alt+ArrowUp');
      const r = await p.evaluate(() => {
        var S = ST._assemblyDialog.state(), tools = document.querySelector('.as-main > .as-tools'), stage = document.querySelector('.as-stage');
        return {
          moved: S.layers[0].m === 'strap' && S.sel === 0,
          beside: tools.getBoundingClientRect().left >= stage.getBoundingClientRect().right - 1,
          place: document.querySelector('.as-head').contains(document.getElementById('asPlace')),
          labelled: Array.prototype.every.call(document.querySelectorAll('.as-seg[id]'), g => g.getAttribute('role') === 'group' && !!g.getAttribute('aria-label')),
          hint: /Alt\+Up/.test(document.getElementById('asHint').textContent)
        };
      });
      t.eq(r, { moved: true, beside: true, place: true, labelled: true, hint: true }, 'Alt+Up moves the selected layer, actions stay in the top bar, settings sit right of the drawing');
      await p.click('.as-row[data-i="0"] [data-mv="1"]');
      const b = await p.evaluate(() => {
        var S = ST._assemblyDialog.state(), first = document.querySelector('.as-row[data-i="0"] [data-mv="-1"]');
        return { down: S.layers[1].m === 'strap' && S.sel === 1, topOff: first.disabled, focus: document.activeElement.getAttribute('data-mv') };
      });
      t.eq(b, { down: true, topOff: true, focus: '1' }, 'Move down button moves the layer and keeps focus on the moved row');
      await p.click('#asShelf details[data-g="Framing"] > summary');
      await p.waitForFunction(() => /Framing/.test(localStorage.getItem('slideToolsAssemblyShelf') || ''), null, { timeout: 2000 }).catch(() => {});
      const sh = await p.evaluate(() => ({ open: document.querySelector('#asShelf details[data-g="Framing"]').open, saved: JSON.parse(localStorage.getItem('slideToolsAssemblyShelf') || '[]') }));
      t.eq(sh, { open: false, saved: ['Framing'] }, 'a shelf group folds and is remembered');
      await p.reload();
      await p.waitForSelector('#asShelf details[data-g="Framing"]', { state: 'attached' });
      t.eq(await p.evaluate(() => document.querySelector('#asShelf details[data-g="Framing"]').open), false, 'a folded shelf group stays folded after reopening');
    }
  },
  {
    name: 'Assembly envelope defaults: vented roof, vapor control, sound floor, stucco, starters, staggered studs',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, A = ST.assembly, S = L.settle, labels = ls => { A.draw({ type: L.typeOf(S(ls.a)), view: 'section', labels: 'text', units: 'in', sel: -1, layers: ls.l }, false); return A.draw.parts.labels.map(x => x.lines.join(' ')); };
        var q = k => L.QS.filter(x => x.k === k)[0];
        var vent = S({ kind: 'roof', ci: 'none' }), ventL = L.build(vent), hot = S({ kind: 'roof' }), hotL = L.build(hot);
        var units = L.build(S({ kind: 'floor', floor: 'units' })), stucco = L.build(S({ kind: 'ext', clad: 'stucco' }));
        var stag = L.build(S({ kind: 'ext', ftype: 'stag', cavt: '3.5' }));
        var starts = L.STARTS.wall.filter(s => !s.int).map(s => s.L()).concat([L.STARTS.floor[1].L()]);
        return {
          ventCav: q('cav').o(vent).map(o => o.v), ventVb: vent.vb,
          ventLabel: labels({ a: vent, l: ventL }).filter(x => /ventilated/.test(x))[0],
          ventFirst: ventL.findIndex(l => l.ca) < ventL.findIndex(l => l.fx), hotVb: hot.vb,
          roofLayers: hotL.filter(l => l.m === hot.ci).map(l => l.t),
          abWall: q('ab').o(S({ kind: 'ext' })).map(o => o.v), abGyp: q('ab').o(S({ kind: 'ext', sheath: 'egyp' })).map(o => o.v),
          zip: L.build(S({ kind: 'ext', ab: 'zip' })).filter(l => /^(zip|ply|wrb)$/.test(l.m)).map(l => l.m), slab: S({ kind: 'floor', floor: 'slab' }).ci,
          units: units.slice(-3).map(l => l.m + ':' + l.text),
          stucco: stucco.slice(0, 2).map(l => l.m),
          startVcl: starts.map(ls => ls.some(l => l.m === 'vcl' || l.m === 'poly')),
          startFrame: L.STARTS.wall.slice(0, 5).map(s => s.L().some(l => !!l.frame)),
          stag: stag.filter(l => l.m === 'batt').length + ' ' + /each stud row/.test(stag.filter(l => l.fx)[0].text)
        };
      });
      t.eq(r, {
        ventCav: ['batt', 'none'], ventVb: 'vcl', ventLabel: 'Min. 2½" ventilated air space with baffles', ventFirst: true, hotVb: 'none',
        roofLayers: [2.5, 2.5], abWall: ['wrb', 'abi', 'zip'], abGyp: ['wrb', 'abi'], zip: ['zip'], slab: 'cb110',
        units: ['rc:Resilient channel @ 24" o.c.', 'gyp:2 layers of ⅝" (16mm) Type X gypsum board', 'gyp:'],
        stucco: ['stucco', 'bpaper'], startVcl: [true, true, true, true, true, true], startFrame: [true, true, true, true, true],
        stag: '2 true'
      }, 'the guided defaults and starters follow the envelope review');
    }
  },
  {
    name: 'Assembly builder polish: studs greyed in Section, icon row buttons, shortcut keys in the hint',
    async run(t) {
      const p = await t.open({ width: 1175, height: 676 });
      await p.goto(t.base + 'assembly.html');
      await p.waitForSelector('#asShelf details', { state: 'attached' });
      await p.click('#asMode [data-v="edit"]');
      await p.click('#asView [data-v="section"]');
      const sec = await p.evaluate(() => document.getElementById('asStuds').disabled);
      await p.click('#asView [data-v="plan"]');
      const r = await p.evaluate(() => {
        var btns = document.querySelectorAll('.as-row .as-grip, .as-row [data-mv], .as-row .as-x');
        return {
          plan: document.getElementById('asStuds').disabled,
          shown: getComputedStyle(document.getElementById('asStuds')).visibility,
          icons: btns.length > 0 && Array.prototype.every.call(btns, b => !!b.querySelector('svg') && !/[\u22ee\u25b2\u25bc\u00d7]/.test(b.textContent)),
          named: Array.prototype.every.call(document.querySelectorAll('.as-row .as-x'), b => !!b.getAttribute('aria-label')),
          keys: document.querySelectorAll('#asHint kbd').length > 0
        };
      });
      t.eq({ sec: sec, plan: r.plan, shown: r.shown, icons: r.icons, named: r.named, keys: r.keys },
        { sec: true, plan: false, shown: 'visible', icons: true, named: true, keys: true }, 'Studs greys in Section, row controls are named icons, the hint shows keys');
    }
  },
  {
    name: 'Assembly numbered roof and floor arrows stay on the drawing at slide text sizes',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = ST.assemblyLib, out = {}, th = Math.atan(8 / 12);
        [['roof', { kind: 'roof' }, th], ['floor', { kind: 'floor', floor: 'units' }, 0]].forEach(function (k) {
          var S = L.settle(k[1]), st = { type: L.typeOf(S), view: 'section', labels: 'numbers', units: 'both', sel: -1, layers: L.build(S) };
          // Distance of each arrow tip along the layers (the drawing is 40" = 720pt long)
          out[k[0]] = [12, 14, 18].every(function (pt) {
            return ST.assembly.fit(st, 888, 468, pt).parts.leaders.every(function (l) {
              var q = l.pts[l.pts.length - 1], v = q[0] * Math.cos(k[2]) + q[1] * Math.sin(k[2]);
              return v > 0 && v < 720;
            });
          });
        });
        return out;
      });
      t.eq(r, { roof: true, floor: true }, 'every numbered arrow lands on the roof or floor at 12, 14 and 18pt');
    }
  }
];
