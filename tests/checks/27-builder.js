// The assembly builder window (react/src, built into js/builder): dragging, search, gallery, magnifier, the 3D view,
// the phone layout, and what passes between it and the panel. Its layer editor is checked in 24-assembly.js.
const crypto = require("crypto"), fs = require("fs"), path = require("path");

const edit = async (t, o) => { const p = await t.open({ width: 1280, height: 760, settle: 100, ...o }); await p.goto(t.base + "assembly.html"); await p.click('#asMode [data-v="edit"]'); return p; };
const layers = p => p.evaluate(() => ST._assemblyDialog.state().layers.map(l => l.m));
module.exports = [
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
  { name: "When 3D cannot open, the assembly stays and can still be placed", async run(t) {
    for (const lost of ["file", "graphics"]) {
      const p = await edit(t);
      if (lost === "file") await p.route("**/scene-*.js", r => r.abort()); else await p.evaluate(() => { HTMLCanvasElement.prototype.getContext = () => null; });
      const was = await layers(p); await p.click('#asLook [data-v="solid"]'); await p.waitForSelector("#asNo3d");
      t.eq(await layers(p), was, "layers, no " + lost);
      await p.click('#asLook [data-v="flat"]');
      t.eq([await p.locator("#asSheet svg").count() > 0, await p.locator("#asPlace").isVisible()], [true, true], "drawing and Place on slide, no " + lost);
    }
  } },
  { name: "Undo: the slider by keyboard, a click on a grip adds no step, a removed layer comes back after other changes", async run(t) {
    const p = await edit(t), first = () => p.evaluate(() => ST._assemblyDialog.state().layers[0].t), colour = () => p.getAttribute("#asColour", "aria-pressed"), undo = async () => { await p.evaluate(() => document.activeElement.blur()); await p.keyboard.press("Control+z"); };
    await p.locator(".as-row").first().click(); const t0 = await first(); await p.locator('#asRows [role="slider"]').focus(); await p.keyboard.press("ArrowRight"); await p.keyboard.press("ArrowRight");
    t.eq(await first() > t0, true, "thicker"); await undo(); t.eq(await first(), t0, "undone");
    await p.click("#asColour"); await p.locator(".as-grip").first().click(); await undo(); t.eq(await colour(), "false", "the change before the click");
    const was = await layers(p); await p.hover(".as-row"); await p.locator("[data-del]").first().click(); await p.click("#asColour"); await p.click("[data-sonner-toast] button");
    t.eq([await layers(p), await colour()], [was, "true"], "the layer is back, the colours stay");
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
  { name: "Material colours: opens on a curved cut, every cut and the slider draw, the guide's style has no curve", async run(t) {
    // Without a graphics card one drawing of the curved cut can take over 20 s, and the picture waits for it
    const p = await edit(t), look = () => p.locator("#asScene canvas").screenshot({ timeout: 90000 }).then(b => b.toString("base64")), chosen = () => p.$$eval('#asCut [aria-pressed="true"]', q => q.map(b => b.dataset.v));
    await p.click("#asColour"); await p.click('#asLook [data-v="solid"]'); await p.waitForSelector("#asScene canvas"); await p.waitForTimeout(3000);
    t.eq(await chosen(), ["curved"], "curved first");
    const curved = await look(), cuts = [];
    for (const v of ["straight", "diagonal"]) { await p.click(`#asCut [data-v="${v}"]`); await p.waitForTimeout(1200); cuts.push(await look()); }
    t.eq(new Set([curved, ...cuts]).size, 3, "three different cuts");
    await p.locator('#asScene [role="slider"]').focus(); await p.keyboard.press("End"); await p.waitForTimeout(2500);
    t.eq(await look() !== cuts[1], true, "pulled apart");
    await p.click('#asCut [data-v="curved"]'); await p.click("#asColour"); await p.waitForTimeout(800);
    t.eq([await p.locator('#asCut [data-v="curved"]').count(), await chosen()], [0, ["straight"]], "back in the guide's style");
  } },
  { name: "Phone: settings in a pull up panel, nothing wider than the screen", async run(t) {
    const p = await edit(t, { width: 390, height: 844 });
    t.eq(await p.evaluate(() => document.documentElement.scrollWidth), 390, "width");
    await p.click("text=Drawing settings"); await p.waitForTimeout(600); await p.click('#asView [data-v="plan"]');
    t.eq(await p.evaluate(() => ST._assemblyDialog.state().view), "plan", "plan");
  } },
  { name: "Place on slide sends the assembly to the panel, the window reopens with it, Cancel closes", async run(t) {
    const p = await edit(t);
    const sent = async id => { await p.evaluate(() => { window.__sent = []; Office.context.ui = { messageParent: m => window.__sent.push(JSON.parse(m)) }; }); await p.click(id); return p.evaluate(() => window.__sent); };
    await p.selectOption("#asStarts", "2"); await p.click('#asPt [data-v="18"]');
    const [msg, ...more] = await sent("#asPlace"), want = await layers(p);
    t.eq([msg.type, msg.pt, msg.st.sel, msg.st.layers.map(l => l.m), more.length], ["place", "18", -1, want, 0], "one message with the assembly");
    t.eq((await sent("#asCancel")).map(m => m.type), ["close"], "cancel");
    // What the panel leaves for the window (js/tools/assembly.js, open)
    await p.evaluate(st => localStorage.setItem("slideToolsAssembly", JSON.stringify({ st, pt: "12", font: "Georgia" })), msg.st); await p.reload(); await p.waitForSelector("#asSheet svg");
    t.eq(await p.evaluate(() => { const S = ST._assemblyDialog.state(); return [S.mode, S.pt, S.font, S.layers.map(l => l.m)]; }), ["edit", "12", "Georgia", want], "the last assembly, ready to edit");
    // One saved by a version before this window, with fewer settings
    await p.evaluate(() => localStorage.setItem("slideToolsAssembly", JSON.stringify({ st: { type: "roof", labels: "text", units: "both", sel: -1, layers: ST.assemblyLib.STARTS.roof[0].L() } }))); await p.reload(); await p.waitForSelector("#asSheet svg");
    t.eq(await p.evaluate(() => { const S = ST._assemblyDialog.state(); return [S.type, S.fast, S.pt]; }), ["roof", true, "14"], "an older one takes the defaults");
  } },
  { name: "Files in js/builder were built from react/src as it is now", async run(t) {
    const root = path.join(__dirname, "../.."), read = f => fs.readFileSync(path.join(root, f), "utf8");
    const sources = ["build.mjs", "package-lock.json", ...fs.readdirSync(path.join(root, "react/src")).sort().map(f => "src/" + f)].map(f => read("react/" + f)).concat(read("css/panel.css").split("* { box-sizing")[0]);
    const built = fs.readdirSync(path.join(root, "js/builder")).filter(f => f !== "source.txt").sort().flatMap(f => [f, read("js/builder/" + f)]).concat(read("css/builder.css"));
    const hash = texts => crypto.createHash("sha256").update(texts.join("\n").replace(/\r/g, "")).digest("hex");
    t.eq(read("js/builder/source.txt").trim().split("\n"), [hash(sources), hash(built)], "run npm run build in react/ and commit the result");
  } }
];
