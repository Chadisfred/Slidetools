// Values from a deck, a settings code or saved settings are data: they never become part of the page, and the pages
// run no script written into them. Each check looks for the image a tampered value tries to add.
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');
const BAD = '"><img class="planted" src="x" onerror="window.__ran = 1">';
const tags = lists => 'window.__tags = ' + JSON.stringify(Object.assign({}, ...Object.keys(lists).map(k => ({ [k + '_N']: '1', [k + '_0']: JSON.stringify(lists[k]) }))));
const open = (t, tool, o) => t.open(Object.assign({ panels: { v: 3, open: tool, noAutoOpen: true } }, o));
const planted = p => p.evaluate(() => [document.querySelectorAll('.planted').length, window.__ran || 0]);
const importCode = async (p, data) => {
  const code = await p.evaluate(d => ST._share.encode(d), Object.assign({ v: 1 }, data));
  await p.evaluate(() => ST.openShare());
  await p.click('#shareTabs [data-v="import"]'); await p.fill('#shareIn', code); await p.click('#shareGo'); await p.waitForTimeout(500);
};
const tableStyle = async t => {
  const p = await open(t, 'tables'), s = await p.evaluate(() => ST._share.parts().filter(x => x.id === 'tableStyles')[0].get()[0]);
  Object.keys(s.props.lines).forEach(k => { s.props.lines[k].on = true; s.props.lines[k].c = BAD; });
  s.props.band = { on: true, color: BAD }; s.name = 'Tampered';
  return s;
};

module.exports = [
  {
    name: 'table style colours from a deck or a settings code stay out of the page',
    async run(t) {
      const s = await tableStyle(t);
      const deck = await open(t, 'tables', { before: tags({ SLIDETOOLS_TABLESTYLES: [s] }) });
      t.eq([await deck.textContent('#tblList .style-name'), await planted(deck)], ['Tampered', [0, 0]], 'from the deck');
      const code = await open(t, 'tables');
      await importCode(code, { tableStyles: [s] });
      t.eq([/Tampered/.test(await code.textContent('#tblList')), await planted(code)], [true, [0, 0]], 'from a settings code');
    }
  },
  {
    name: 'style ids from a deck stay out of the page, in the lists and the editors',
    async run(t) {
      const s = await tableStyle(t);
      const before = tags({ SLIDETOOLS_TABLESTYLES: [Object.assign(s, { id: BAD })], SLIDETOOLS_STYLES: [{ id: BAD, name: 'Body', font: t.FX.font }], SLIDETOOLS_SHAPESTYLES: [{ id: 1, name: 'Card', props: { fillType: 'Solid', fillColor: '#0071E3' } }] });
      for (const [tool, list, field] of [['tables', '#tblList', '#tbF_body_ts'], ['shapestyles', '#ssList', '#ssText']]) {
        const p = await t.open({ before, panels: { v: 3, open: tool, noAutoOpen: true, levels: { [tool]: 2 } } });
        await p.click(list + ' [aria-label="Edit style"]');
        t.eq([await p.locator(field + ' option').count(), await planted(p)], [2, [0, 0]], tool);
      }
    }
  },
  {
    name: 'style previews take only a colour and a font name, not other CSS',
    async run(t) {
      const css = '#000000;position:fixed;top:0', font = n => Object.assign({}, t.FX.font, n);
      const before = tags({
        SLIDETOOLS_STYLES: [{ id: 1, name: 'A', font: font({ color: css }) }, { id: 2, name: 'B', font: font({ name: '\n;position:fixed;top:0;x:' }) }, { id: 3, name: 'C', font: font({ name: 'Georgia', color: '#123456' }) }],
        SLIDETOOLS_SHAPESTYLES: [{ id: 1, name: 'Card', props: { lineVisible: true, lineColor: css, lineWeight: 1 } }]
      });
      for (const [tool, list, rows] of [['styles', '#styleList', 3], ['shapestyles', '#ssList', 1]]) {
        const p = await open(t, tool, { before });
        t.eq(await p.evaluate(l => { const all = [...document.querySelectorAll(l + ' *')]; return [document.querySelectorAll(l + ' .style-row').length, all.filter(e => getComputedStyle(e).position === 'fixed').length]; }, list), [rows, 0], tool);
        if (rows === 3) t.ok(/Georgia/.test(await p.innerHTML(list)) && /#123456/i.test(await p.innerHTML(list)), 'a real font and colour still show');
      }
    }
  },
  {
    name: 'saved colours that are not hex codes are left out, the others are kept',
    async run(t) {
      const list = [{ hex: BAD, name: 'Bad' }, { hex: '#123456', name: 'Good' }, null, { name: 'None' }];
      const mine = p => p.evaluate(() => ST._colours.get().map(c => c.hex));
      for (const tool of ['colours', 'elements']) {
        const p = await open(t, tool, { before: tags({ SLIDETOOLS_COLOURS: list }) });
        t.eq([await mine(p), await planted(p)], [['#123456'], [0, 0]], tool + ', from the deck');
      }
      const p = await open(t, 'colours');
      await importCode(p, { colours: list.slice(0, 2) });
      t.eq([await mine(p), await planted(p)], [['#123456'], [0, 0]], 'from a settings code');
    }
  },
  {
    name: 'an Elements colour saved on this computer stays out of the page, a hex one still works',
    async run(t) {
      const withColour = c => open(t, 'elements', { storage: { slideToolsSettings: JSON.stringify({ elColor: c }) } });
      t.eq(await planted(await withColour('#' + BAD)), [0, 0], 'tampered');
      t.ok(/#12AB34/.test(await (await withColour('#12AB34')).innerHTML('#elKinds')), 'the drawings take the hex colour');
    }
  },
  {
    name: 'the builder takes its area only as numbers',
    async run(t) {
      const go = async area => {
        const p = await t.open({ width: 1280, height: 760, settle: 100, storage: { slideToolsAssembly: JSON.stringify({ area }) } });
        await p.goto(t.base + 'assembly.html'); await p.waitForSelector('#asSheet svg');
        return [await planted(p), await p.getAttribute('#asSheet rect[stroke-dasharray="4 4"]', 'width')];
      };
      for (const k of ['x', 'y', 'w', 'h']) t.eq(await go(Object.assign({ x: 50, y: 50, w: 700, h: 400 }, { [k]: BAD })), [[0, 0], '888'], k);
      t.eq(await go({ x: 50, y: 50, w: 700, h: 400 }), [[0, 0], '700'], 'a real area is used');
    }
  },
  {
    name: 'neither page runs script written into it',
    async run(t) {
      for (const page of ['taskpane.html', 'assembly.html']) {
        const p = await t.open({ settle: 100 });
        await p.goto(t.base + page);
        const blocked = await p.evaluate(bad => new Promise(done => {
          document.addEventListener('securitypolicyviolation', e => done(e.effectiveDirective));
          setTimeout(done, 3000, 'nothing blocked');
          document.body.insertAdjacentHTML('beforeend', '<p title="' + bad + '</p>');
        }), BAD);
        t.eq([blocked, await p.evaluate(() => window.__ran || 0)], ['script-src-attr', 0], page);
      }
    }
  },
  {
    // The script can't run here, so this reads it
    name: 'the uninstaller deletes no folder of the user with what is in it',
    async run(t) {
      const cmd = fs.readFileSync(path.join(ROOT, 'install/Uninstall-SlideTools.cmd'), 'utf8');
      t.eq((cmd.match(/^.*(?:rmdir|del) .*ST_DIR.*$/gm) || []).map(l => l.trim()), ['if exist "%ST_DIR%\\slidetools-manifest.xml" del /f /q "%ST_DIR%\\slidetools-manifest.xml"', 'rmdir "%ST_DIR%" 2>nul'], 'what it removes');
      t.eq(/[^\r]\n/.test(cmd), false, 'Windows line ends');
    }
  }
];
