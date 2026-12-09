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
      t.budget('colours: syncs to colour text in 4 shapes', c.syncs, 7);
    }
  }
];
