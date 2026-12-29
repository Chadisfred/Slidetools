// Checks the published add-in: every file is the one in this folder, and the panel and the assembly builder open
// with Microsoft's real Office library. Outside PowerPoint the panel runs in preview mode, so nothing touches a deck.
// Usage: node tests/live.js [address]. GitHub runs it after each publish (.github/workflows/live.yml).
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');
const { chromium } = require('playwright');

const ROOT = path.join(__dirname, '..');
const read = f => fs.readFileSync(path.join(ROOT, f));
const site = process.argv[2] || String(read('slidetools-manifest.xml')).match(/SourceLocation DefaultValue="([^"]+\/)taskpane\.html/)[1];
const files = execFileSync('git', ['ls-files'], { cwd: ROOT, encoding: 'utf8' }).trim().split('\n')
  .filter(f => !/^(tests|react)\/|(^|\/)\.|\.md$/.test(f)); // Pages turns .md into pages and leaves out names that start with a dot
const wait = ms => new Promise(r => setTimeout(r, ms));

async function wrong(list) {
  const out = [];
  await Promise.all(list.map(async f => {
    try {
      const r = await fetch(site + f + '?live=' + Date.now(), { signal: AbortSignal.timeout(30000) });
      if (!r.ok) out.push(f + ': answers ' + r.status);
      else if (!Buffer.from(await r.arrayBuffer()).equals(read(f))) out.push(f + ': differs from this folder');
    } catch (e) { out.push(f + ': ' + e.message); }
  }));
  return out.sort();
}

(async () => {
  // A publish can take a few minutes to reach every server
  let bad = await wrong(files);
  for (let i = 0; bad.length && i < 10; i++) { await wait(30000); bad = await wrong(bad.map(b => b.split(': ')[0])); }

  const browser = await chromium.launch(), page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
  page.on('pageerror', e => bad.push('page error: ' + e.message));
  page.on('console', m => { if (m.type() === 'error') bad.push('console: ' + m.text()); });
  const step = async (name, fn) => { try { await fn(); } catch (e) { bad.push(name + ': ' + String(e.message).split('\n')[0]); } };
  await step('panel', async () => {
    await page.goto(site + 'taskpane.html');
    await page.waitForFunction(() => /Preview mode/.test(document.getElementById('ruler').textContent), null, { timeout: 30000 });
    const version = await page.evaluate(() => document.querySelector('script[src^="js/core.js"]').getAttribute('src').split('?v=')[1]);
    if (version !== JSON.parse(read('version.json')).panel) bad.push('panel: loads version ' + version);
    const empty = await page.evaluate(() => ST.tools.map(t => t.id).filter(id => { ST.openTool(id); const c = document.querySelector('section.tool[data-tool=' + id + '] .tool-body'); return !c || c.children.length < 2; }));
    if (empty.length) bad.push('panel: tools that did not open: ' + empty.join(', '));
  });
  await step('assembly builder', async () => {
    await page.goto(site + 'assembly.html');
    await page.waitForSelector('#asSheet svg', { timeout: 30000 });
  });
  await browser.close();

  console.log(bad.length ? bad.join('\n') + '\n\n' + bad.length + ' problems at ' + site : files.length + ' files match and both pages open at ' + site + ', version ' + JSON.parse(read('version.json')).panel);
  process.exit(bad.length ? 1 : 0);
})();
