// Tool checks: Elements fade, Snap shared across tools, Tables roles, Colours apply.
const select = (p, ids, slide) => p.evaluate(([ids, slide]) => { __m.selSlide = slide || 's1'; __m.sel = { shapes: ids, text: null }; ST.refreshSelection(); }, [ids, slide]).then(() => p.waitForTimeout(350));

module.exports = [
  {
    name: 'Elements fade angles and compass',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        var E = ST._elements, out = {};
        ['top', 'topright', 'right', 'bottomright', 'bottom', 'bottomleft', 'left', 'topleft'].forEach(function (k) {
          var S = Object.assign({}, ST.state, { elKind: 'fade', elFdDir: k, elFdTitle: 'A\nB', elFdFrom: '25', elFdTo: '70', _pic: { rId: 'rId9', iw: 100, ih: 150 } });
          var x = E.elementXml('fade', S, { x: 0, y: 0, w: 2000000, h: 3000000 }, 'accent1', 10).xml;
          var lin = x.match(/<a:lin ang="(\d+)" scaled="(\d)"/);
          out[k] = lin[1] / 60000 + ' ' + lin[2];
        });
        out.typed = ['30', '400', '-45', 'abc'].map(a => JSON.stringify(E.fadeAngle({ elFdDir: 'angle', elFdAng: a }))).join(' ');
        return out;
      });
      t.eq(r.top, '90 0', 'top'); t.eq(r.right, '180 0', 'right'); t.eq(r.bottom, '270 0', 'bottom'); t.eq(r.left, '0 0', 'left');
      t.eq(r.topright, '135 1', 'top right corner'); t.eq(r.bottomleft, '315 1', 'bottom left corner');
      t.ok(/"deg":30/.test(r.typed) && /"deg":40/.test(r.typed) && /"deg":315/.test(r.typed), 'typed angles wrap: ' + r.typed);
      await p.click('.el-tile[data-kind=fade]'); await p.waitForTimeout(100);
      await p.click('#elFdDir button[data-v=bottomleft]');
      t.eq(await p.$eval('#elFdAng', e => e.value), '225', 'angle box follows the compass');
      await p.fill('#elFdAng', 'x');
      t.eq(await p.$eval('#elFdAngHelp', e => e.textContent), 'Angle must be a number of degrees, such as 45.', 'bad angle message');
    }
  },
  {
    name: 'Elements are built with as few boxes as possible',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      const r = await p.evaluate(() => {
        var E = ST._elements, box = { x: 100, y: 50, w: 216 }, parse = x => new DOMParser().parseFromString(x, 'application/xml').documentElement;
        var kids = el => Array.prototype.filter.call(el.children, c => c.localName !== 'nvGrpSpPr' && c.localName !== 'grpSpPr');
        var A = 'http://schemas.openxmlformats.org/drawingml/2006/main', all = (el, n) => Array.prototype.slice.call(el.getElementsByTagNameNS(A, n));
        var out = {};
        var stat = E.elementXml('stat', Object.assign({}, ST.state), box, 'accent1', 10);
        var s = parse(stat.xml), rows = all(s, 'tr');
        out.stat = {
          root: s.localName, name: stat.name, sp: (stat.xml.match(/<p:sp>/g) || []).length, cols: all(s, 'gridCol').length, rows: rows.length,
          spans: rows.map(tr => all(tr, 'tc').map(tc => tc.getAttribute('gridSpan') || (tc.getAttribute('hMerge') ? 'm' : '1')).join()),
          bullets: all(rows[2], 'buChar').length, style: all(s, 'tableStyleId').length,
          // the outline and the two rules, in the dark shade, and a header coloured line between the title and the value
          lines: rows.map(tr => { var tc = all(tr, 'tc')[0]; return ['lnL', 'lnT', 'lnR', 'lnB'].map(n => all(tc, n)[0].getAttribute('w') === '0' ? '-' : n.slice(2)).join(''); }),
          inner: all(all(rows[0], 'tc')[0], 'lnR')[0].getAttribute('w') !== '0' && all(all(rows[0], 'tc')[1], 'lnL')[0].getAttribute('w') !== '0'
        };
        var big = parse(E.elementXml('bignum', Object.assign({}, ST.state), box, 'accent1', 10).xml), cell = all(big, 'tc')[0];
        out.big = { root: big.localName, cells: all(big, 'tc').length, lines: ['lnL', 'lnT', 'lnR', 'lnB'].map(n => all(cell, n)[0].getAttribute('w') !== '0') };
        var pt = parse(E.elementXml('pointer', Object.assign({}, ST.state), box, 'accent1', 10).xml), k = kids(pt);
        var off = el => { var o = el.getElementsByTagNameNS(A, 'off')[0], x = el.getElementsByTagNameNS(A, 'ext')[0]; return [+o.getAttribute('y'), +x.getAttribute('cy')]; };
        var bands = k.slice(0, 3).map(off);
        out.pointer = { count: k.length, touching: bands[0][0] + bands[0][1] === bands[1][0] && bands[1][0] + bands[1][1] === bands[2][0] };
        out.fade = ['top', 'bottomright', 'left'].map(d => {
          var S = Object.assign({}, ST.state, { elKind: 'fade', elFdDir: d, elFdTitle: 'Head', _pic: { rId: 'rId9', iw: 100, ih: 150 } });
          var g = parse(E.elementXml('fade', S, { x: 0, y: 0, w: 200, h: 300 }, 'accent1', 10).xml), c = kids(g);
          return c.map(x => x.localName).join() + ' ' + (c[1].textContent === 'Head');
        });
        return out;
      });
      t.eq(r.stat, { root: 'graphicFrame', name: 'Element Stat card 10', sp: 0, cols: 2, rows: 4, spans: ['1,1', '2,m', '2,m', '2,m'], bullets: 2, style: 0,
        lines: ['LTR-', 'L-RB', 'LTRB', 'LTRB'], inner: true }, 'stat card is one table');
      t.eq(r.big, { root: 'graphicFrame', cells: 1, lines: [true, false, false, false] }, 'big number is one cell with a left line');
      t.eq(r.pointer, { count: 5, touching: true }, 'pointer card: 3 touching bands and 2 pointers');
      t.eq(r.fade, ['pic,sp true', 'pic,sp true', 'pic,sp true'], 'image fade: picture and one fade holding the headline');
    }
  },
  {
    name: 'Placing a stat card adds one table and selects it',
    async run(t) {
      const p = await t.open({ deck: 'picture', panels: { v: 2, open: 'elements', noAutoOpen: true } });
      await p.click('.el-tile[data-kind=stat]'); await p.waitForTimeout(100);
      await p.click('#elPlace [data-v=size]'); await p.waitForTimeout(100);
      const c = await t.count(p, async () => { await p.click('#elPlaceBtn'); });
      const r = await p.evaluate(async () => {
        var f = await ST.zip.readZip(ST.zip.b64ToBytes(__m.inserted[__m.inserted.length - 1].b64), n => /slides\/slide\d+\.xml$/.test(n));
        var x = f[0].text;
        return { frames: (x.match(/name="Element Stat card \d+"/g) || []).length, table: /<a:tbl>/.test(x), groups: /name="Element[^"]*"[^>]*\/><p:cNvGrpSpPr/.test(x) };
      });
      t.eq(r, { frames: 1, table: true, groups: false }, 'one stat card table on the slide');
      t.budget('place a stat card: slide exports', c.exports, 1);
      t.budget('place a stat card: inserts', c.inserts, 1);
    }
  },
  {
    name: 'plain numbers as steps of g read formulas the right way',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        var L = { g: 1, col: 1, row: 1, gap: 1, vgap: 1, w: 1, h: 1 }, vars = { g: 0.25, col: 1.5, row: 1, gap: 0.25, vgap: 0.25, w: 2, h: 1 };
        var cases = [['1.5', null], ['w+0.5', null], ['+1', 'w'], ['w*2', null], ['2col', null], ['1.5*2', null], ['1.5in', null], ['1.5"', null], ['12pt', null], ['(w-1)/2', null], ['-1', null], ['w/h', null], ['2cm', null], ['x', null]];
        var round = v => v === null ? null : Math.round(v * 10000) / 10000;
        return {
          g: cases.map(c => round(ST.evaluate(c[0], vars, c[1], { plain: 0.25, lengths: L }))),
          inch: cases.map(c => round(ST.evaluate(c[0], vars, c[1]))),
          pt: round(ST.evaluatePt('12pt+1in')), count: ST.evaluate('3', null, null)
        };
      });
      t.eq(r.g, [0.375, 2.125, 2.25, 4, 3, 0.75, 1.5, 1.5, 0.1667, 0.875, -0.25, 0.5, 0.7874, null], 'plain numbers are steps of g');
      t.eq(r.inch, [1.5, 2.5, 3, 4, 3, 3, 1.5, 1.5, 0.1667, 0.5, -1, 2, 0.7874, null], 'without the setting, plain numbers are inches');
      t.eq([r.pt, r.count], [84, 3], 'points boxes and plain counts unchanged');
    }
  },
  {
    name: 'the settings menu switches plain numbers to steps of g',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'resize', noAutoOpen: true } });
      const toggle = async () => {
        await p.click('#settingsBtn'); await p.waitForTimeout(100);
        await p.click('.menu button:has-text("Plain numbers are steps of g")'); await p.waitForTimeout(250);
      };
      await select(p, ['100']);
      const before = await p.evaluate(() => ({ calc: document.getElementById('calc').textContent, ruler: document.getElementById('ruler').textContent }));
      const c = await t.count(p, toggle, 300);
      const g = await p.evaluate(() => ({ on: ST.state.unitG, spacing: ST.grid.spacing, calc: document.getElementById('calc').textContent, title: document.getElementById('calc').title,
        ruler: document.getElementById('ruler').textContent, rulerTip: (document.querySelector('#ruler .ruler-in') || {}).title, saved: JSON.parse(localStorage.getItem('slideToolsSettings') || '{}').unitG }));
      t.ok(/ in /.test(before.calc) && / in/.test(before.ruler), 'inches first before: ' + before.calc + ' | ' + before.ruler);
      t.ok(g.on && /^Selected: [\d.≈]+g x [\d.≈]+g$/.test(g.calc) && / in$/.test(g.title), 'Size readout in g with inches in the tooltip: ' + g.calc + ' | ' + g.title);
      t.ok(!/ in/.test(g.ruler) && / in$/.test(g.rulerTip), 'ruler in g: ' + g.ruler + ' | ' + g.rulerTip);
      t.eq(g.saved, true, 'setting saved');
      t.budget('switch plain numbers to g: PowerPoint runs', c.runs, 0);
      // Resize with a plain 6 makes the shape 6g wide
      await p.fill('#resW', '6'); await p.waitForTimeout(200);
      t.ok(/^Width = 6g$/.test(await p.$eval('#calc', e => e.textContent)), 'Width = 6g');
      const before2 = await p.evaluate(() => __m.byId('100').left);
      await p.evaluate(() => { ST.state.arrNudge = '1'; return ST._arrange.nudge(1, 0); }); await p.waitForTimeout(300);
      const moved = await p.evaluate(b => Math.round((__m.byId('100').left - b) * 100) / 100, before2);
      t.eq(moved, Math.round(g.spacing * 72 * 100) / 100, 'Nudge by 1 moves one g');
      await toggle();
      t.ok(/^Width = 6 in/.test(await p.$eval('#calc', e => e.textContent)), 'back to inches');
    }
  },
  {
    name: 'Snap settings are shared by Grid, Position and Size',
    async run(t) {
      const p = await t.open({ panels: { stacked: true, v: 2, levels: { layout: 3, arrange: 3, resize: 3 } } });
      const dupes = await p.evaluate(() => { var c = {}; document.querySelectorAll('[id]').forEach(e => { c[e.id] = (c[e.id] || 0) + 1; }); return Object.keys(c).filter(k => c[k] > 1); });
      t.eq(dupes, [], 'duplicate ids');
      const segs = () => p.evaluate(() => [...document.querySelectorAll('section.tool [data-snap=mode]')].map(s => [...s.children].filter(b => b.classList.contains('on')).map(b => b.dataset.v).join('')));
      await p.click('section.tool[data-tool=resize] [data-snap=mode] [data-v=fine]'); await p.waitForTimeout(150);
      t.ok((await segs()).every(v => v === 'fine'), 'Steps chosen in Size shows everywhere');
      await p.click('section.tool[data-tool=layout] [data-snap=mode] [data-v=cells]'); await p.waitForTimeout(150);
      t.ok((await segs()).every(v => v === 'cells'), 'Columns chosen in Grid shows everywhere');
    }
  },
  {
    name: 'Tables column roles',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'tables', noAutoOpen: true } });
      const guess = await p.evaluate(() => ST._tables.guessRoles(__m.byId('tbl').table.values));
      t.eq(guess, ['C', 'C', 'L', 'D'], 'guessed roles');
      await select(p, ['tbl']);
      await p.waitForTimeout(300);
      const chips = await p.evaluate(() => [...document.querySelectorAll('#tblRoles .role-chip')].map(b => b.className.match(/role-([CLD])/)[1]));
      t.eq(chips, ['C', 'C', 'L', 'D'], 'role chips for the selected table');
    }
  },
  {
    name: 'Colours fill and text',
    async run(t) {
      const p = await t.open({ panels: { v: 2, open: 'colours', noAutoOpen: true } });
      await select(p, ['104'], 's3');
      await p.click('#colTarget [data-v=fill]');
      await p.click('#colTheme .swatch:nth-child(5)');
      await p.waitForTimeout(300);
      t.eq(await p.evaluate(() => __m.byId('104').fill.foregroundColor), '#4472C4', 'fill is Accent 1');
      await select(p, ['100', '101', '102', '103']);
      await p.click('#colTarget [data-v=text]');
      const c = await t.count(p, () => p.click('#colTheme .swatch:nth-child(6)'), 400);
      t.eq(await p.evaluate(() => ['100', '101', '102', '103'].map(id => __m.font(id).color)), ['#ED7D31', '#ED7D31', '#ED7D31', '#ED7D31'], 'text is Accent 2');
      t.budget('colours: syncs to colour text in 4 shapes', c.syncs, 4);
    }
  }
];
