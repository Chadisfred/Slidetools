// Uses each tool the way nobody would: random selections, odd values and random clicks, looking for code that crashes.
// Not part of npm test. SEED is the first seed and RUNS how many, and a seed always gives the same steps:
//   CHECKS=fuzz SEED=100 RUNS=20 node tests/run.js
// Some errors come from what the simulated PowerPoint leaves out, so look at the code before calling one a bug. Those
// known so far are in GAPS. Add one only when real PowerPoint always has the part that is missing.
const SEED = Number(process.env.SEED) || 1, RUNS = Number(process.env.RUNS) || 20, STEPS = 40;
const ODD = ['', ' ', '0', '-1', '1e9', '0.0001', '1/0', '1 1/2', '((', 'abc', '=1+', '50%', '1,5', '12in', '#12', '#GGGGGG', '"><b>', '\u{1F600}', 'a | b | c\n|\n||', 'x'.repeat(3000)];
const GAPS = /reading '(setSolidColor|textRange|getItemOrNullObject|displayDialogAsync|load|clear)'|setting '(visible|autoSizeSetting)'|getSelectedTextRangeOrNullObject is not a function/;

function random(seed) {
  return () => { seed = (seed + 0x6D2B79F5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
}

// Runs in the page: one random step. Returns what it did, for the report.
function step([r1, r2, r3, odd]) {
  const pick = (list, r) => list[Math.floor(r * list.length)];
  if (r1 < 0.12) {
    const all = __m.shapes || (__m.slides[0] && __m.slides[0].shapes) || [], ids = (all.items || all).map(s => s.id).filter(() => (r2 = (r2 * 9301 + 0.2113) % 1) < r3);
    __m.sel = Array.isArray(__m.sel) ? ids : { slides: [__m.slides[0].id], shapes: ids };
    ST.refreshSelection();
    return 'select ' + (ids.join(',') || 'nothing');
  }
  const seen = [...document.querySelectorAll('#stack button, #stack input:not([type=file]), #stack select, #stack textarea, #stack [role=button]')].filter(e => e.offsetParent && !e.disabled);
  const e = pick(seen, r2);
  if (!e) return 'nothing to use';
  const label = e.tagName.toLowerCase() + ' ' + (e.id || e.getAttribute('aria-label') || e.title || e.textContent || '').trim().slice(0, 40);
  if (e.tagName === 'SELECT') e.selectedIndex = Math.floor(r3 * e.options.length);
  else if (e.tagName === 'TEXTAREA' || (e.tagName === 'INPUT' && !/^(checkbox|radio|button)$/.test(e.type))) e.value = odd;
  else { e.click(); return 'click ' + label; }
  e.dispatchEvent(new Event('input', { bubbles: true })); e.dispatchEvent(new Event('change', { bubbles: true }));
  return 'set ' + label + ' to ' + JSON.stringify(e.value.slice(0, 30));
}

module.exports = Array.from({ length: RUNS }, (_, i) => SEED + i).map(seed => ({
  name: 'seed ' + seed,
  async run(t) {
    const r = random(seed), tool = t.IDS[seed % t.IDS.length], deck = ['text', 'picture', 'live'][Math.floor(r() * 3)];
    const p = await t.open({ deck, panels: { v: 3, open: tool, levels: { [tool]: 3 }, noAutoOpen: true } });
    const found = [], steps = [];
    p.on('pageerror', e => { if (!GAPS.test(e.message)) found.push(e.stack || e.message); });
    // The panel catches its own errors and logs them, so a crash shows up here and not as a page error
    p.on('console', m => { if (m.type() === 'error' && /(Type|Reference|Range|Syntax)Error/.test(m.text()) && !GAPS.test(m.text())) found.push(m.text()); });
    if (deck === 'live') await p.evaluate(() => { __m.add([[50, 50, 100, 60], [200, 50, 100, 60], [50, 200, 100, 60]]); });
    for (let n = 0; n < STEPS && !found.length; n++) {
      steps.push(await p.evaluate(step, [r(), r(), r(), ODD[Math.floor(r() * ODD.length)]]));
      await p.waitForTimeout(40);
    }
    await p.waitForTimeout(300);
    const shown = await p.evaluate(() => (document.querySelector('#stack').innerText.match(/.*(\bNaN\b|\bundefined\b|\[object Object\]).*/) || [])[0]);
    if (shown) found.push('the panel shows: ' + shown.slice(0, 200));
    t.errors.length = 0;
    if (found.length) throw new Error(tool + ', ' + deck + ' deck\n' + found[0].split('\n').slice(0, 5).join('\n') + '\nsteps, the last one first: ' + steps.reverse().slice(0, 12).join(' < '));
  }
}));
