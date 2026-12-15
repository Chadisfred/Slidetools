// Shared helpers: tools use the ones in core instead of keeping their own copies, and a missing
// PowerPoint feature is reported in one wording.
const fs = require('fs');
const path = require('path');

const ROOT = path.join(__dirname, '..', '..');
const jsFiles = () => ['js', 'js/tools'].flatMap(d => fs.readdirSync(path.join(ROOT, d)).filter(f => f.endsWith('.js')).map(f => d + '/' + f));

module.exports = [
  {
    name: 'ST.require, colour and number helpers',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        const out = {};
        out.have = ST.require('1.5', 'work with selected text');
        out.missing = ST.require('1.11', 'work with selected text');
        out.missingText = document.getElementById('toast').textContent;
        out.check = ST.require(false, 'format existing tables', '1.9', 'Use Insert table instead.');
        out.checkText = document.getElementById('toast').textContent;
        out.plain = ST.unsupportedText('read guides');
        out.rgb = [ST.color.toRgb('#1D1D1F'), ST.color.toRgb('ff8000'), ST.color.toRgb('')];
        out.fromRgb = ST.color.fromRgb([29, 29, 31]);
        out.hex = [ST.color.hex(' 1d1d1f '), ST.color.hex('#ABCDEF'), ST.color.hex('red'), ST.color.hex(null)];
        const box = document.createElement('input');
        const field = v => { box.value = v; return ST.fieldNumber(box, 7, 20); };
        out.field = [field('2.345'), field('3*4'), field('99'), field(''), field('-1'), field('abc')];
        return out;
      });
      t.eq([r.have, r.missing, r.check], [true, false, false], 'require answers');
      t.eq(r.missingText, "This version of PowerPoint can't work with selected text. It needs PowerPoint API 1.11.", 'message for a version');
      t.eq(r.checkText, "This version of PowerPoint can't format existing tables. It needs PowerPoint API 1.9. Use Insert table instead.", 'message for a tool check');
      t.eq(r.plain, "This version of PowerPoint can't read guides.", 'message without a version');
      t.eq(r.rgb, [[29, 29, 31], [255, 128, 0], [0, 0, 0]], 'toRgb');
      t.eq(r.fromRgb, '#1D1D1F', 'fromRgb');
      t.eq(r.hex, ['#1D1D1F', '#ABCDEF', null, null], 'hex');
      t.eq(r.field, [2.35, 12, 20, 7, 7, 7], 'fieldNumber');
    }
  },
  {
    name: 'tools keep no copies of shared helpers',
    async run(t) {
      const found = [];
      for (const f of jsFiles()) {
        const text = fs.readFileSync(path.join(ROOT, f), 'utf8');
        if (/This PowerPoint version/.test(text)) found.push(f + ': says "This PowerPoint version" (use ST.require or ST.unsupportedText)');
        if (!/^js\/(rebuild|chartcore)\.js$/.test(f) && /\b[A-Z_]+\s*=\s*"http:\/\/schemas\.openxmlformats\.org/.test(text)) found.push(f + ': defines an XML namespace (use ST.rebuild.NS_*)');
        if (f.startsWith('js/tools/') && /function \w+\(id\b[^)]*\)\s*\{[^}]*ST\.evaluate\(\$\(id\)/.test(text)) found.push(f + ': has its own number box reader (use ST.fieldNumber)');
        if (f !== 'js/core.js' && /toString\(16\)\)\.slice\(-2\)/.test(text)) found.push(f + ': builds hex colours by hand (use ST.color.fromRgb)');
        if (f !== 'js/core.js' && /class="seg seg' \+/.test(text)) found.push(f + ': builds segmented buttons by hand (use ST.ui.segHtml)');
        if (f !== 'js/core.js' && /addEventListener\("click"[^\n]*getAttribute\("data-v"\)/.test(text)) found.push(f + ': wires segmented buttons by hand (use ST.ui.onSeg)');
        if (!/^js\/(core|share)\.js$/.test(f) && /JSON\.parse\(/.test(text)) found.push(f + ': parses JSON itself (use ST.readJson)');
        if (/"Couldn't [^"]*\. " \+ \(?ST\.errorText/.test(text)) found.push(f + ': words a failed change itself (use ST.failText)');
        if (f !== 'js/core.js' && /className = "link-btn"/.test(text)) found.push(f + ': makes link buttons by hand (use ST.ui.linkButton)');
      }
      t.eq(found, [], 'copies of shared helpers');
    }
  },
  {
    name: 'JSON, failure and link button helpers',
    async run(t) {
      const p = await t.open();
      const r = await p.evaluate(() => {
        const box = document.createElement('div');
        let clicks = 0;
        const b = ST.ui.linkButton(box, 'Unlink', () => clicks++);
        b.click();
        return {
          json: [ST.readJson('{"a":1}'), ST.readJson(''), ST.readJson('{bad'), ST.readJson(null, {}), ST.readJson('5', {}), ST.readJson('[1]', [])],
          fail: ST.failText('change the slide', { code: 'AccessDenied' }),
          button: [box.children.length, b.className, b.textContent, clicks]
        };
      });
      t.eq(r.json, [{ a: 1 }, null, null, {}, {}, [1]], 'readJson');
      t.eq(r.fail, "Couldn't change the slide. The presentation is read only or locked, so it can't be changed.", 'failText');
      t.eq(r.button, [1, 'link-btn', 'Unlink', 1], 'linkButton');
    }
  },
  {
    name: 'no function is written twice',
    async run(t) {
      // Every named function body (function f, var f = function, ST.f = function) and every option
      // callback ({ key: function }), with comments and spacing taken out. Two bodies that match are
      // one helper kept twice: move it to core or a shared module, or give the option a default, and
      // call it from both. Short bodies are left out.
      const MIN = 40;
      const seen = new Map(), found = [];
      for (const f of jsFiles()) {
        const text = fs.readFileSync(path.join(ROOT, f), 'utf8');
        const re = /(?:function\s+([A-Za-z_$][\w$]*)|([A-Za-z_$][\w$.]*)\s*=\s*function|([A-Za-z_$][\w$]*)\s*:\s*function)\s*\([^)]*\)\s*\{/g;
        let m;
        while ((m = re.exec(text))) {
          let i = re.lastIndex, depth = 1;
          while (i < text.length && depth) { const c = text[i]; if (c === '{') depth++; else if (c === '}') depth--; i++; }
          const body = text.slice(re.lastIndex, i - 1).replace(/\/\/[^\n]*/g, '').replace(/\s+/g, ' ').trim();
          if (body.length < MIN) continue;
          const where = f + ' ' + (m[1] || m[2] || m[3] + ':') + ' line ' + text.slice(0, m.index).split('\n').length;
          if (seen.has(body)) found.push(where + ' repeats ' + seen.get(body));
          else seen.set(body, where);
        }
      }
      t.eq(found, [], 'functions written twice');
    }
  },
  {
    name: 'tools reach each other through public names, not test handles',
    async run(t) {
      // ST._name handles are for tests only
      const ALLOWED = [];
      const files = jsFiles(), owner = {}, found = [];
      for (const f of files) for (const m of fs.readFileSync(path.join(ROOT, f), 'utf8').matchAll(/ST\.(_[a-zA-Z]+)\s*=[^=]/g)) owner[m[1]] = f;
      for (const f of files) {
        if (ALLOWED.includes(f)) continue;
        for (const m of fs.readFileSync(path.join(ROOT, f), 'utf8').matchAll(/ST\.(_[a-zA-Z]+)/g)) {
          if (owner[m[1]] && owner[m[1]] !== f && !found.includes(f + ' uses ST.' + m[1])) found.push(f + ' uses ST.' + m[1]);
        }
      }
      t.eq(found, [], 'test handles used by other files');
      t.ok(await (async () => { const p = await t.open(); return p.evaluate(() => !!(ST.picture && ST.picture.capped && ST.position && ST.position.nudge && ST.snap && ST.snap.build && ST.palette && ST.palette.mine)); })(), 'public names are there');
    }
  },
  {
    name: 'every check file has its own number',
    async run(t) {
      const nums = fs.readdirSync(__dirname).filter(f => f.endsWith('.js')).map(f => f.split('-')[0]);
      t.eq(nums.filter((n, i) => nums.indexOf(n) !== i), [], 'numbers used twice');
    }
  }
];
