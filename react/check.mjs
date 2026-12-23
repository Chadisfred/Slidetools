// Runs the add-in's own builder window checks (tests/checks/24-assembly.js) on dist/assembly.html, and times both
// windows. Usage: node build.mjs && node check.mjs
import { createRequire } from "node:module";
import http from "node:http";
import { existsSync, readFileSync, statSync } from "node:fs";
import { extname, join } from "node:path";

const require = createRequire(import.meta.url), { chromium } = require("playwright");
const repo = join(import.meta.dirname, ".."), TYPES = { ".html": "text/html", ".js": "application/javascript", ".css": "text/css" };
const server = http.createServer((q, r) => {
  const f = join(repo, decodeURIComponent(q.url.split("?")[0]));
  if (!f.startsWith(repo) || !existsSync(f) || statSync(f).isDirectory()) return r.writeHead(404).end();
  r.writeHead(200, { "Content-Type": TYPES[extname(f)] || "application/octet-stream" }).end(readFileSync(f));
});
await new Promise(r => server.listen(0, "127.0.0.1", r));
const root = `http://127.0.0.1:${server.address().port}/`, base = root + "react/dist/";
const browser = await chromium.launch({ args: ["--use-angle=swiftshader", "--enable-unsafe-swiftshader"] });

// The page has Copy SVG where the add-in has Place on slide, the only difference the checks may see
const module = { exports: [] };
new Function("module", "require", readFileSync(join(repo, "tests/checks/24-assembly.js"), "utf8").replaceAll("asPlace", "asCopy"))(module, require);
// What only this window does
const edit = async (t, o) => { const p = await t.open({ width: 1280, height: 760, ...o }); await p.goto(t.base + "assembly.html"); await p.click('#asMode [data-v="edit"]'); return p; };
const layers = p => p.evaluate(() => ST._assemblyDialog.state().layers.map(l => l.m));
const own = [
  { name: "Drag a layer by its grip, one undo puts it back", async run(t) {
    const p = await edit(t), was = await layers(p), from = await p.locator(".as-row .as-grip").nth(0).boundingBox(), to = await p.locator(".as-row").nth(2).boundingBox();
    await p.mouse.move(from.x + 5, from.y + 9); await p.mouse.down(); await p.mouse.move(from.x + 5, to.y + to.height, { steps: 25 }); await p.waitForTimeout(300); await p.mouse.up();
    const now = await layers(p);
    t.eq([now.indexOf(was[0]) > 0, now.length], [true, was.length], "the first layer moved down");
    await p.evaluate(() => document.activeElement.blur()); await p.keyboard.press("Control+z");
    t.eq(await layers(p), was, "one undo");
  } },
  { name: "Search adds a layer and changes a setting, Undo in the message puts a removed layer back", async run(t) {
    const p = await edit(t), was = await layers(p);
    await p.click("#asFind"); await p.keyboard.type("exterior gyp"); await p.keyboard.press("Enter");
    t.eq((await layers(p)).length, was.length + 1, "added");
    await p.keyboard.press("Control+k"); await p.keyboard.type("material colours"); await p.keyboard.press("Enter");
    t.eq(await p.getAttribute("#asColour", "aria-pressed"), "true", "setting changed");
    await p.hover(".as-row"); await p.locator("[data-del]").first().click();
    t.eq((await layers(p)).length, was.length, "removed");
    await p.click("[data-sonner-toast] button");
    t.eq((await layers(p)).length, was.length + 1, "back");
  } },
  { name: "Gallery opens a starter of another type, the slider sets a thickness, the total follows", async run(t) {
    const p = await edit(t);
    await p.click("#asBrowse"); await p.click("text=Slab on grade");
    t.eq(await p.evaluate(() => ST._assemblyDialog.state().type), "floor", "a floor");
    await p.locator(".as-row").first().click(); await p.locator('#asRows [role="slider"]').focus(); await p.keyboard.press("ArrowRight"); await p.waitForTimeout(900);
    t.eq([await p.evaluate(() => ST._assemblyDialog.state().layers[0].t), (await p.textContent("#asTotal")).slice(0, 4)], [4.125, "12⅝\""], "an eighth more");
  } },
  { name: "Magnifier follows the pointer, three.js loads only for 3D, a layer picked in 3D is picked in the list", async run(t) {
    const p = await edit(t), scripts = () => p.evaluate(() => performance.getEntriesByType("resource").filter(r => /scene/.test(r.name)).length);
    await p.click("#asZoom"); await p.hover("#asSheet", { position: { x: 300, y: 150 } });
    t.eq(await p.locator('[aria-label="Magnified drawing"] .sheet').count(), 2, "the glass");
    t.eq(await scripts(), 0, "not loaded yet");
    await p.click('#asLook [data-v="solid"]'); await p.waitForSelector("#asScene canvas"); await p.waitForTimeout(2500);
    t.eq(await scripts(), 1, "loaded once");
    await p.mouse.click(512, 345); await p.waitForTimeout(300);
    t.eq(await p.evaluate(() => ST._assemblyDialog.state().sel), 0, "the siding");
    t.eq(await p.locator("#asRows > .lit").getAttribute("data-i"), "0", "and in the list");
  } },
  { name: "Every material, starter and kind of framing can be built in 3D", async run(t) {
    const p = await edit(t); p.setDefaultTimeout(15000);
    await p.click('#asLook [data-v="solid"]'); await p.waitForSelector("#asScene canvas");
    for (const type of ["roof", "floor", "wall"]) { await p.click(`#asType [data-v="${type}"]`); for (const v of await p.$$eval("#asStarts option", os => os.map(o => o.value))) if (v) await p.selectOption("#asStarts", v); }
    await p.selectOption("#asStarts", "0");
    for (const v of ["dbl", "stag", "std"]) { await p.selectOption('[data-pick="ftype"]', v); await p.waitForTimeout(100); }
    await p.evaluate(() => document.querySelectorAll("#asShelf [data-add]").forEach(b => b.click())); await p.waitForTimeout(1500);
    t.eq(await p.locator("#asScene canvas").count(), 1, "still drawing");
  } },
  { name: "3D names every layer and its framing, a name picks its layer, Material colours leaves the guide's style", async run(t) {
    const p = await edit(t); await p.click('#asLook [data-v="solid"]'); await p.waitForSelector("#asNames button"); await p.waitForTimeout(1500);
    t.eq((await p.$$eval("#asNames button", q => q.map(e => e.textContent))).sort(), (await p.evaluate(() => ST._assemblyDialog.state().layers.flatMap(l => [l.text, l.frame]).filter(Boolean))).sort(), "names");
    t.eq((await p.getAttribute("#asNames path", "d")).split("M").length - 1, await p.locator("#asNames button").count(), "an arrow each");
    await p.click("#asNames button >> text=Gypsum board");
    t.eq(await p.evaluate(() => { const S = ST._assemblyDialog.state(); return S.layers[S.sel].text; }), "Gypsum board", "picked");
    await p.click('#asCut [data-v="diagonal"]'); await p.waitForTimeout(500);
    t.eq((await p.getAttribute("#asNames path", "d")).includes("NaN"), false, "arrows on a diagonal cut");
    await p.click("#asColour"); await p.waitForTimeout(500);
    t.eq([await p.locator("#asNames").count(), await p.locator("#asScene canvas").count()], [0, 1], "real materials");
  } },
  { name: "Phone: settings in a pull up panel, nothing wider than the screen", async run(t) {
    const p = await edit(t, { width: 390, height: 844 });
    t.eq(await p.evaluate(() => document.documentElement.scrollWidth), 390, "width");
    await p.click("text=Drawing settings"); await p.waitForTimeout(600); await p.click('#asView [data-v="plan"]');
    t.eq(await p.evaluate(() => ST._assemblyDialog.state().view), "plan", "plan");
  } }
];
let failed = 0;
for (const c of [...module.exports.filter(c => /assembly\.html/.test(c.run)), ...own]) {
  const errors = [], pages = [];
  const t = {
    base,
    async open(o) { const p = await browser.newPage({ viewport: o }); p.on("pageerror", e => errors.push(e.message)); p.setDefaultTimeout(5000); pages.push(p); return p; },
    eq(a, b, m) { if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${m}\n   got      ${JSON.stringify(a)}\n   expected ${JSON.stringify(b)}`); }
  };
  try { await c.run(t); if (errors.length) throw new Error(errors.join(" | ")); console.log("ok   " + c.name); }
  catch (e) { failed++; console.log("FAIL " + c.name + "\n   " + e.message.slice(0, 700)); }
  for (const p of pages) await p.close();
}

if (process.argv.includes("--time")) {
  const median = a => a.sort((x, y) => x - y)[a.length >> 1].toFixed(0) + " ms";
  for (const [name, url] of [["current", root + "assembly.html"], ["React  ", base + "assembly.html"]]) {
    const open = [], pick = [];
    for (let i = 0; i < 7; i++) {
      const p = await browser.newPage({ viewport: { width: 1175, height: 676 } });
      await p.route(/appsforoffice/, r => r.fulfill({ contentType: "application/javascript", body: "" }));
      await p.addInitScript(() => { new MutationObserver((_, o) => { if (document.querySelector("#asSheet svg")) { window.__drawn = performance.now(); o.disconnect(); } }).observe(document, { childList: true, subtree: true }); });
      const cdp = await p.context().newCDPSession(p);
      await cdp.send("Emulation.setCPUThrottlingRate", { rate: 4 });
      await p.goto(url);
      await p.waitForFunction(() => window.__drawn);
      open.push(await p.evaluate(() => window.__drawn));
      await p.click('#asMode [data-v="edit"]');
      // From a click to the next painted frame
      pick.push(await p.evaluate(() => new Promise(r => { const t = performance.now(); document.querySelector('#asUnits [data-v="mm"]').click(); requestAnimationFrame(() => setTimeout(() => r(performance.now() - t))); })));
      await p.close();
    }
    console.log(name, "opens in", median(open), " redraws after a click in", median(pick), "(processor slowed 4 times)");
  }
}
await browser.close(); server.close();
process.exit(failed ? 1 : 0);
