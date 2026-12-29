// Runs the Slide Tools test suite: node tests/run.js [name filter]
// Serves the add-in from this folder's parent, loads it in Chromium with a simulated
// PowerPoint (mock-office.js) and runs every check in tests/checks.
const http = require('http');
const fs = require('fs');
const path = require('path');
const { chromium } = require('playwright');

const ROOT = path.join(__dirname, '..');
const MOCK = fs.readFileSync(path.join(__dirname, 'mock-office.js'), 'utf8');
const FX = {
  slide: fs.readFileSync(path.join(__dirname, 'fixtures/slide.b64'), 'utf8').trim(),
  theme: fs.readFileSync(path.join(__dirname, 'fixtures/theme.b64'), 'utf8').trim(),
  charts: fs.readFileSync(path.join(__dirname, 'fixtures/charts.b64'), 'utf8').trim(),
  // A plain text style font, for checks that need a saved text style (in the page: __fx.font)
  font: JSON.parse(fs.readFileSync(path.join(__dirname, 'fixtures/text-style-font.json'), 'utf8'))
};
const TYPES = { '.html': 'text/html', '.js': 'application/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png', '.svg': 'image/svg+xml', '.xml': 'application/xml' };
const IDS = ['resize', 'snap', 'arrange', 'layout', 'copies', 'typography', 'colours', 'styles', 'shapestyles', 'corners', 'elements', 'images', 'tables', 'charts', 'assembly', 'animate', 'match', 'deckcheck'];
// CHECKS=fuzz runs tests/fuzz in place of tests/checks
const DIR = process.env.CHECKS || 'checks';

function serve() {
  const server = http.createServer((req, res) => {
    const file = path.join(ROOT, decodeURIComponent(req.url.split('?')[0]));
    if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
    res.writeHead(200, { 'Content-Type': TYPES[path.extname(file)] || 'application/octet-stream' });
    fs.createReadStream(file).pipe(res);
  });
  return new Promise(r => server.listen(0, '127.0.0.1', () => r(server)));
}

// SAVE_SLIDES=folder keeps every slide the add-in hands to PowerPoint, for tests/validate to check
const SAVE = process.env.SAVE_SLIDES;
let saved = 0;
async function saveSlides(p, name) {
  const list = await p.evaluate(() => ((window.__m && __m.inserted) || []).map(i => i.b64)).catch(() => []);
  fs.mkdirSync(SAVE, { recursive: true });
  for (const b64 of list) fs.writeFileSync(path.join(SAVE, String(++saved).padStart(3, '0') + ' ' + name.replace(/[^\w -]+/g, '').slice(0, 80) + '.pptx'), Buffer.from(b64, 'base64'));
}

// Budgets: the most PowerPoint work an action may take. Printed after the run.
const budgets = [];

(async () => {
  const filter = process.argv[2] || '';
  const server = await serve();
  const base = 'http://127.0.0.1:' + server.address().port + '/';
  const browser = await chromium.launch();
  const files = fs.readdirSync(path.join(__dirname, DIR)).filter(f => f.endsWith('.js')).sort();
  let passed = 0, failed = 0;

  for (const f of files) {
    const checks = require(path.join(__dirname, DIR, f));
    for (const c of checks) {
      const name = f.replace(/\.js$/, '') + ': ' + c.name;
      if (filter && name.indexOf(filter) < 0) continue;
      const pages = [];
      const errors = [];
      const t = {
        IDS, FX, base,
        // Opens the panel. opts: deck ("text" or "picture"), panels (saved arrangement),
        // storage (extra localStorage items), width, height, before (script run before the panel).
        async open(opts = {}) {
          const p = await browser.newPage({ viewport: { width: opts.width || 340, height: opts.height || 1400 } });
          p.on('pageerror', e => errors.push(e.message));
          await p.route(/appsforoffice/, r => r.fulfill({ contentType: 'application/javascript', body: MOCK }));
          const storage = Object.assign({ slideToolsSwapOk: '1', slideToolsPanels: JSON.stringify(opts.panels || { v: 3, open: 'layout', noAutoOpen: true }) }, opts.storage || {});
          await p.addInitScript(([deck, fx, storage, before]) => {
            window.__deck = deck; window.__fx = fx;
            if (!sessionStorage.getItem('__tests')) {
              localStorage.clear();
              Object.keys(storage).forEach(k => localStorage.setItem(k, storage[k]));
              sessionStorage.setItem('__tests', '1');
            }
            if (before) (0, eval)(before);
          }, [opts.deck || 'text', FX, storage, opts.before || '']);
          await p.goto(base + 'taskpane.html');
          await p.waitForFunction(() => window.ST && ST.inOffice !== undefined && document.querySelector('#stack .tool'));
          await p.waitForTimeout(opts.settle || 700);
          pages.push(p);
          return p;
        },
        // Counts PowerPoint work while fn runs, after the panel has settled.
        async count(p, fn, settle = 600) {
          await p.evaluate(() => { Object.keys(window.__count).forEach(k => { window.__count[k] = 0; }); });
          await fn();
          await p.waitForTimeout(settle);
          return p.evaluate(() => Object.assign({}, window.__count));
        },
        budget(label, actual, max) {
          budgets.push({ label, actual, max });
          if (actual > max) throw new Error(label + ': ' + actual + ' is over the budget of ' + max);
        },
        ok(cond, msg) { if (!cond) throw new Error(msg); },
        // Compares with tests/fixtures/<name>.json, written on the first run or with UPDATE_SNAPSHOTS=1
        snapshot(name, actual) {
          const file = path.join(__dirname, 'fixtures', name + '.json');
          if (process.env.UPDATE_SNAPSHOTS || !fs.existsSync(file)) { fs.writeFileSync(file, JSON.stringify(actual, null, 1) + '\n'); return; }
          t.eq(actual, JSON.parse(fs.readFileSync(file, 'utf8')), name + ' differs from tests/fixtures/' + name + '.json');
        },
        eq(a, b, msg) { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) throw new Error((msg || 'values differ') + '\n      got      ' + x + '\n      expected ' + y); },
        errors
      };
      const started = Date.now();
      try {
        await c.run(t);
        if (errors.length && !c.allowErrors) throw new Error('page errors: ' + errors.join(' | '));
        passed++;
        console.log('  ok    ' + name + '  (' + (Date.now() - started) + ' ms)');
      } catch (e) {
        failed++;
        console.log('  FAIL  ' + name + '\n      ' + String(e.message || e).split('\n').join('\n      '));
      }
      for (const p of pages) { if (SAVE) await saveSlides(p, name); await p.close(); }
    }
  }

  if (budgets.length) {
    console.log('\nBudgets');
    for (const b of budgets) console.log('  ' + (b.actual > b.max ? 'OVER ' : '     ') + b.label.padEnd(52) + String(b.actual).padStart(4) + ' / ' + b.max);
  }
  console.log('\n' + passed + ' passed, ' + failed + ' failed');
  await browser.close();
  server.close();
  process.exit(failed ? 1 : 0);
})();
