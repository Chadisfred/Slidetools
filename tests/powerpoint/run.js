// Tests the add-in in the real PowerPoint for Windows, with nobody at the keyboard:
//   node tests/powerpoint/run.js [name filter] [--live]
// Opens a scratch deck, clicks Slide Tools Panel, connects to the panel and runs checks.js. The panel
// runs the files in this folder, or the published ones with --live. PowerPoint itself (powerpoint.ps1)
// makes the test shapes and reads the results back, so the add-in never marks its own work.
// Results and a picture of every slide go to tests/powerpoint/results.
const { execFileSync, spawn } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

const ROOT = path.join(__dirname, '../..'), SITE = 'https://chadisfred.github.io/Slidetools/', PORT = 9333;
const OUT = path.join(__dirname, 'results');
const live = process.argv.includes('--live'), filter = process.argv.slice(2).filter(a => a !== '--live')[0] || '';
const wait = ms => new Promise(r => setTimeout(r, ms));

function ppt(verb, args) {
  const json = Buffer.from(JSON.stringify(args || {})).toString('base64');
  const out = execFileSync('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(__dirname, 'powerpoint.ps1'), verb, ppt.deck || '-', json], { encoding: 'utf8', timeout: 60000, stdio: ['ignore', 'pipe', 'pipe'] });
  return JSON.parse(out);
}
// Runs fn until it gives something, for at most the given seconds
async function until(what, seconds, fn) {
  let last = '';
  for (const end = Date.now() + seconds * 1000; Date.now() < end; await wait(1000)) {
    try { const r = await fn(); if (r) return r; } catch (e) { last = ' ' + String(e.stderr || e.message).trim().split('\n')[0]; }
  }
  throw new Error(what + ' did not happen in ' + seconds + ' seconds.' + last);
}

async function main() {
  if (process.platform !== 'win32') throw new Error('This needs PowerPoint for Windows.');
  if (ppt('running')) throw new Error('PowerPoint is open. Close it first, so no open deck is touched.');
  fs.rmSync(OUT, { recursive: true, force: true }); fs.mkdirSync(OUT, { recursive: true });
  const temp = fs.mkdtempSync(path.join(fs.realpathSync.native(os.tmpdir()), 'slidetools-'));
  ppt.deck = path.join(temp, 'slidetools-test.pptx');
  fs.writeFileSync(ppt.deck, Buffer.from(fs.readFileSync(path.join(ROOT, 'tests/fixtures/slide.b64'), 'utf8'), 'base64'));

  // The panel is an Edge web view. These two settings open it to Playwright on this computer only, and
  // keep its saved settings in the temporary folder, away from the ones the person uses.
  spawn(ppt('path'), [ppt.deck], { detached: true, stdio: 'ignore', env: Object.assign({}, process.env, {
    WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: '--remote-debugging-port=' + PORT, WEBVIEW2_USER_DATA_FOLDER: path.join(temp, 'webview') }) }).unref();
  let browser, p, before, failed = 0;
  const lines = [], say = s => { console.log(s); lines.push(s); };
  try {
    await until('Opening the scratch deck', 90, () => ppt('ready'));
    await until('Finding Slide Tools Panel on the Home tab', 60, () => ppt('panel'));
    browser = await until('Connecting to the panel', 60, () => require('playwright').chromium.connectOverCDP('http://127.0.0.1:' + PORT));
    const context = browser.contexts()[0];
    const find = name => until('Finding ' + name, 60, () => context.pages().find(x => x.url().includes('/' + name)));
    p = await find('taskpane.html');
    if (!live) await context.route(u => u.href.startsWith(SITE), r => {
      const file = path.join(ROOT, decodeURIComponent(new URL(r.request().url()).pathname.replace('/Slidetools/', '')));
      return file.startsWith(ROOT + path.sep) && fs.existsSync(file) ? r.fulfill({ path: file }) : r.fulfill({ status: 404 });
    });
    before = await p.evaluate(() => JSON.stringify(Object.assign({}, localStorage)));
    const errors = [];
    p.on('pageerror', e => errors.push(e.message));
    const fresh = async () => {
      await p.evaluate(() => { localStorage.clear(); localStorage.setItem('slideToolsSwapOk', '1'); localStorage.setItem('slideToolsPanels', JSON.stringify({ v: 3, open: 'layout', noAutoOpen: true })); });
      await p.reload();
      await p.waitForFunction(() => window.ST && ST.inOffice && document.querySelector('#stack .tool'), null, { timeout: 30000 });
    };
    await fresh();
    say('Slide Tools ' + await p.evaluate(() => ST.version) + (live ? ' (published)' : ' (this folder)'));

    const t = {
      p, find, ppt, OUT, ROOT, wait,
      eq(a, b, msg) { const x = JSON.stringify(a), y = JSON.stringify(b); if (x !== y) throw new Error(msg + '\n      got      ' + x + '\n      expected ' + y); },
      ok(cond, msg) { if (!cond) throw new Error(msg); },
      near(a, b, msg) { if (a.length !== b.length || a.some((v, i) => !(Math.abs(v - b[i]) < 0.1))) throw new Error(msg + '\n      got      ' + a + '\n      expected ' + b); },
      shape: name => ppt('shapes').find(s => s.name === name),
      // Selects shapes in PowerPoint and waits for the panel to notice
      async select(...names) {
        ppt('select', { names });
        await p.waitForFunction(n => ST.selection.count === n, names.length, { timeout: 10000 });
        await wait(500);
      },
      open: (tool, state) => p.evaluate(([tool, state]) => { Object.assign(ST.state, state); ST.emit('reset'); ST.changed(); ST.openTool(tool); }, [tool, state || {}]),
      // Clicks a button and waits for the message that says it is done
      async click(sel, message) {
        await p.evaluate(() => { document.getElementById('toast').textContent = ''; });
        await p.click(sel);
        const text = await until('A message after ' + sel, 30, () => p.textContent('#toast'));
        if ((message && !message.test(text)) || await p.evaluate(() => /bad/.test(document.getElementById('toast').className))) throw new Error('The panel said: ' + text);
        return text;
      }
    };
    for (const c of require('./checks')) {
      if (filter && !c.name.includes(filter)) continue;
      errors.length = 0;
      const n = ppt('slide');
      try {
        const skipped = await c.run(t);
        if (errors.length) throw new Error('page errors: ' + errors.join(' | '));
        say((skipped ? '  skip  ' : '  ok    ') + c.name + (skipped ? ': ' + skipped : ''));
      } catch (e) { failed++; say('  FAIL  ' + c.name + '\n      ' + String(e.message || e)); }
      try { ppt('export', { file: path.join(OUT, 'slide-' + n + '.png') }); } catch (e) { say('      no picture of slide ' + n); }
      for (const x of context.pages()) if (x !== p && x.url().includes('assembly.html')) await x.click('#asCancel').catch(() => {});
    }
    ppt('save', { file: path.join(OUT, 'deck.pptx') });
  } finally {
    if (p && before) await p.evaluate(s => { localStorage.clear(); const o = JSON.parse(s); Object.keys(o).forEach(k => localStorage.setItem(k, o[k])); }, before).catch(() => {});
    if (browser) await browser.close().catch(() => {});
    try { ppt('close'); } catch (e) { say('PowerPoint could not be closed: ' + e.message.split('\n')[0]); }
    fs.writeFileSync(path.join(OUT, 'results.txt'), lines.join('\n') + '\n');
  }
  say(failed ? failed + ' failed' : 'All passed');
  return failed;
}

main().then(failed => process.exit(failed ? 1 : 0), e => { console.error(String(e.message || e)); process.exit(1); });
