// Compares the working folder with main, to check a change before it is merged:
//   node tests/compare.js checks   runs each new or changed check on main's code. A check that passes there does not
//                                  test the change.
//   node tests/compare.js look     takes pictures of every tool on both, and saves main and now side by side for the
//                                  ones that differ, in the folder "look"
// Add another branch or commit to compare with something other than origin/main. Run git fetch first.
const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFileSync, spawnSync } = require('child_process');

const ROOT = path.join(__dirname, '..');
const [what, ref = 'origin/main'] = process.argv.slice(2);
if (what !== 'checks' && what !== 'look') { console.error('Usage: node tests/compare.js checks|look [branch]'); process.exit(2); }
const git = (...a) => execFileSync('git', a, { cwd: ROOT, encoding: 'utf8' }).trim();
const base = git('merge-base', ref, 'HEAD');
const main = path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'slidetools-')), 'main');
const run = (root, env, filter) => spawnSync('node', ['tests/run.js', ...(filter ? [filter] : [])], { cwd: root, encoding: 'utf8', env: Object.assign({}, process.env, env), maxBuffer: 1 << 28 });

// Main's code with today's tests
function todaysTests() { fs.rmSync(path.join(main, 'tests'), { recursive: true }); fs.cpSync(path.join(ROOT, 'tests'), path.join(main, 'tests'), { recursive: true }); }

function checks() {
  const dir = 'tests/checks', was = {};
  for (const f of fs.readdirSync(path.join(main, dir))) if (f.endsWith('.js')) was[f] = require(path.join(main, dir, f));
  todaysTests();
  let proven = 0, count = 0;
  for (const f of fs.readdirSync(path.join(ROOT, dir)).filter(f => f.endsWith('.js')).sort()) {
    const area = f.replace(/\.js$/, '') + ': ';
    const changed = require(path.join(ROOT, dir, f)).filter(c => !(was[f] || []).some(b => b.name === c.name && String(b.run) === String(c.run))).map(c => area + c.name);
    if (!changed.length) continue;
    const out = run(main, {}, area).stdout;
    for (const name of changed) {
      const failed = out.includes('  FAIL  ' + name + '\n');
      count++; if (failed) proven++;
      console.log((failed ? '  proven  ' : '  WEAK    ') + name + (failed ? '' : out.includes('  ok    ' + name + '  (') ? '\n          also passes without the change' : '\n          did not run'));
    }
  }
  console.log('\n' + (count ? proven + ' of ' + count + ' new or changed checks fail without the change' : 'No new or changed checks'));
  return proven < count ? 1 : 0;
}

async function look() {
  const { chromium } = require('playwright');
  const out = path.join(ROOT, 'look'), a = path.join(main, '..', 'was'), b = path.join(main, '..', 'now');
  fs.rmSync(out, { recursive: true, force: true }); fs.mkdirSync(out);
  todaysTests();
  for (const [root, to] of [[main, a], [ROOT, b]]) {
    const r = run(root, { CHECKS: 'look', LOOK_OUT: to });
    if (r.status && root === ROOT) { console.error(r.stdout + r.stderr); return 1; }
  }
  const read = (d, f) => fs.existsSync(path.join(d, f)) ? fs.readFileSync(path.join(d, f)) : null;
  const browser = await chromium.launch(), page = await browser.newPage();
  const names = [...new Set([a, b].flatMap(d => fs.existsSync(d) ? fs.readdirSync(d) : []))].sort();
  let n = 0;
  for (const f of names) {
    const x = read(a, f), y = read(b, f);
    if (x && y && x.equals(y)) continue;
    n++;
    const img = i => i ? '<img src="data:image/png;base64,' + i.toString('base64') + '">' : '<p>Not there</p>';
    await page.setContent('<body style="margin:0;font:14px sans-serif;background:#888"><div style="display:inline-flex;gap:16px;padding:16px;align-items:flex-start"><div>Main<br>' + img(x) + '</div><div>Now<br>' + img(y) + '</div></div>');
    await page.locator('body > div').screenshot({ path: path.join(out, f) });
    console.log('  changed  look/' + f);
  }
  await browser.close();
  console.log('\n' + n + ' of ' + names.length + ' pictures differ from main');
  return 0;
}

(async () => {
  git('worktree', 'add', '--detach', main, base);
  let code = 1;
  try {
    fs.symlinkSync(path.join(ROOT, 'node_modules'), path.join(main, 'node_modules'));
    code = what === 'checks' ? checks() : await look();
  } finally { git('worktree', 'remove', '--force', main); fs.rmSync(path.join(main, '..'), { recursive: true, force: true }); }
  process.exit(code);
})();
