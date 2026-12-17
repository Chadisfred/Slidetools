/* Assembly tool (id "assembly"): opens the assembly builder in a dialog, then places the drawing on the slide
   as one picture with its callouts as native PowerPoint shapes (text boxes, leaders with arrowheads, numbered
   circles and a key), grouped so the drawing and the callouts move apart. Text is set in points on the slide,
   whatever the drawing's scale. Drawing code is in js/assembly.js, materials in js/assemblylib.js. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$, R = ST.rebuild;

  var defaults = { asPt: "14", asFit: "grid", asLast: "" };
  ST.addDefaults(defaults);

  var STORE = "slideToolsAssembly"; // what the dialog opens with, and the slide's space
  var MARGIN = 36; // points around the slide when the grid area isn't set
  var GROUP = "Assembly callouts", PICTURE = "Assembly drawing";

  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 3v18M9 3v18M15 3v18"/><path d="M9 6l6 3M9 10l6 3M9 14l6 3"/><path d="M19 8h2M19 14h2"/></svg>';

  var MARKUP =
    '<button class="btn primary" id="asOpen">Open builder</button>' +
    '<div class="sublabel label-row">Text size' + ST.info("Callout text is set in points on the slide. The drawing is scaled to fit around it.", "About text size") + '</div>' +
    ST.ui.segHtml("asPt", [["12", "12 pt"], ["14", "14 pt"], ["18", "18 pt"]]) +
    '<div class="sublabel label-row">Place in' + ST.info("Grid area: the area set in Grid, or the slide less 0.5 in. Selected shape: fits the drawing in the shape's box and replaces the shape.", "About placing") + '</div>' +
    ST.ui.segHtml("asFit", [["grid", "Grid area"], ["selection", "Selected shape"]]) +
    '<button class="btn" id="asPlace" title="Place the last assembly again">Place last assembly</button>' +
    '<div class="help" id="asStatus"></div>';

  var dialog = null;

  function last() { return ST.readJson(ST.state.asLast, null); }

  // ---------- Native callouts ----------
  // fit: ST.assembly.fit's answer, at: the top left of the drawing's box on the slide. Returns { xml, name }.
  function calloutsXml(t, at, firstId) {
    var S = R.shapes, P2 = t.parts, k = t.k, id = firstId + 2, kids = [];
    var black = R.colourXml("#000000");
    var map = function (x, y) { var p = t.map(x, y); return [at.x + p[0], at.y + p[1]]; };
    var fs = ST.assembly.FS * t.ks * k, lead = ST.assembly.LEAD * t.ks * k;
    var bb = [Infinity, Infinity, -Infinity, -Infinity];
    var grow = function (x, y, w, h) { bb[0] = Math.min(bb[0], x); bb[1] = Math.min(bb[1], y); bb[2] = Math.max(bb[2], x + w); bb[3] = Math.max(bb[3], y + h); };
    var runs = function (lines, sz) { return lines.map(function (l, i) { return { t: l, sz: sz, c: black, br: i > 0 }; }); };
    var noInset = { l: 0, t: 0, r: 0, b: 0 };
    P2.labels.forEach(function (L, i) {
      var p = map(L.x, L.y), w = L.w * k * 1.08 + 2, h = L.h * k, x = L.right ? p[0] + L.w * k - w : p[0];
      kids.push(S.sp(id++, "Label " + (i + 1), { x: x, y: p[1], w: w, h: h }, { text: S.txBody([S.para(runs(L.lines, fs), { align: L.right ? "r" : "l", lead: lead })], noInset) }));
      grow(x, p[1], w, h);
    });
    P2.leaders.forEach(function (L, i) {
      var pts = L.pts.map(function (q) { return map(q[0], q[1]); });
      kids.push(S.freeform(id++, "Leader " + (i + 1), pts, L.head === "fill" ? { w: L.w * k, c: black, head: "triangle", headW: "med", headLen: "lg" } : { w: L.w * k, c: black, head: "arrow" }));
      pts.forEach(function (q) { grow(q[0], q[1], 0, 0); });
    });
    P2.circles.forEach(function (c) {
      var p = map(c.cx, c.cy), r = c.r * k;
      kids.push(S.sp(id++, "Callout " + c.n, { x: p[0] - r, y: p[1] - r, w: 2 * r, h: 2 * r }, { geom: "ellipse", fill: R.colourXml("#FFFFFF"), line: { w: c.w * k, c: black },
        text: S.txBody([S.para(runs([String(c.n)], c.fs * k), { align: "ctr" })], noInset, "ctr") }));
      grow(p[0] - r, p[1] - r, 2 * r, 2 * r);
    });
    if (P2.legend) {
      var L = P2.legend, p = map(L.x, L.y), w = L.w * k * 1.08 + 2, h = L.h * k;
      var paras = L.items.map(function (it) { return S.para(runs([it.n + ".\t" + it.lines[0]].concat(it.lines.slice(1)), fs), { hang: L.ind * k, lead: lead, spcAft: 3 * t.ks * k }); });
      kids.push(S.sp(id++, "Key", { x: p[0], y: p[1], w: w, h: h }, { text: S.txBody(paras, noInset) }));
      grow(p[0], p[1], w, h);
    }
    if (!kids.length) return { xml: "", next: id };
    return { xml: S.group(firstId + 1, GROUP, { x: bb[0], y: bb[1], w: bb[2] - bb[0], h: bb[3] - bb[1] }, kids), next: id };
  }

  // The drawing alone as PNG bytes, drawn three times the size it takes on the slide
  function png(svg, w, h) {
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () {
        var c = document.createElement("canvas"); c.width = Math.max(1, Math.round(w * 3)); c.height = Math.max(1, Math.round(h * 3));
        var g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, c.width, c.height); g.drawImage(img, 0, 0, c.width, c.height);
        var data = c.toDataURL("image/png").split(",")[1], bin = atob(data), bytes = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        resolve(bytes);
      };
      img.onerror = function () { reject(new Error("The drawing couldn't be turned into a picture.")); };
      img.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
    });
  }

  // Where the assembly goes: the grid area, or the slide less a margin
  function gridBox(size) {
    var g = ST.grid && ST.grid.valid ? ST.grid : ST.calculate();
    if (g.valid && g.maxW > 0 && g.maxH > 0) return { x: g.left * PT, y: g.top * PT, w: g.maxW * PT, h: g.maxH * PT };
    return { x: MARGIN, y: MARGIN, w: size.w - 2 * MARGIN, h: size.h - 2 * MARGIN };
  }

  // ---------- Placing ----------
  // The template's body font, so the callouts match the deck's text ("" when the theme can't be read)
  function bodyFont(context) {
    return ST.theme.get(context).then(function (parts) { return ST.theme.fontsOf(parts).body || ""; }).catch(function () { return ""; });
  }

  function place(st) {
    if (!ST.needOffice() || !ST.require(R.supported(), "place an assembly", "1.8")) return;
    if (!st || !st.layers || !st.layers.length) { ST.toast("Build an assembly first: click Open builder.", true); return; }
    var pt = +ST.state.asPt || 14, fromSel = ST.state.asFit === "selection", missing = false, placed = null;
    ST.run(function (context) {
      var sel = context.presentation.getSelectedShapes();
      sel.load("items/id,items/name,items/left,items/top,items/width,items/height");
      return context.sync().then(function () {
        if (fromSel && sel.items.length !== 1) { ST.toast("Select one shape to place the assembly in, or choose Grid area.", true); return null; }
        return ST.confirmSwap("place an assembly with native callouts").then(function (ok) {
          if (!ok) return null;
          return bodyFont(context);
        }).then(function (font) {
          if (font === null || font === undefined) return null;
          var s = sel.items[0], st2 = Object.assign({}, st, { sel: -1, font: font || "" });
          // The fit is worked out before the slide is read, so the picture can be made first
          var pre = fromSel ? { x: s.left, y: s.top, w: s.width, h: s.height } : null;
          var box0 = pre || gridBox({ w: 960, h: 540 }), fit = ST.assembly.fit(st2, box0.w, box0.h, pt);
          var bw = (fit.parts.body[2] - fit.parts.body[0]) * fit.k, bh = (fit.parts.body[3] - fit.parts.body[1]) * fit.k;
          // Plain paths cut to their layers, so Convert to Shape in PowerPoint keeps every line inside its layer
          var flat = ST.assembly.flatten(fit.parts.svg);
          return png(flat, bw, bh).then(function (bytes) {
            return R.edit(context, function (doc, extra) {
              var tree = doc.getElementsByTagNameNS(R.NS_P, "spTree")[0], old = null, box = box0;
              if (fromSel) {
                old = R.matchShapes(doc, [{ left: s.left, top: s.top, width: s.width, height: s.height, name: s.name, id: s.id }], ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"])[0];
                if (!old) { missing = true; return { count: 0 }; }
              } else {
                box = gridBox(ST.anim.slideSize(extra.files));
                if (Math.abs(box.w - box0.w) > 0.5 || Math.abs(box.h - box0.h) > 0.5) fit = ST.assembly.fit(st2, box.w, box.h, pt);
              }
              var at = { x: box.x + (box.w - fit.w) / 2, y: box.y + (box.h - fit.h) / 2 };
              var b0 = fit.map(fit.parts.body[0], fit.parts.body[1]);
              var pb = { x: at.x + b0[0], y: at.y + b0[1], w: (fit.parts.body[2] - fit.parts.body[0]) * fit.k, h: (fit.parts.body[3] - fit.parts.body[1]) * fit.k };
              var first = Math.max(1, R.maxId(doc)) + 1;
              var pic = R.shapes.picture(first, PICTURE, pb, extra.addImage(bytes, "png"), extra.addImage(new TextEncoder().encode(flat), "svg"));
              var call = calloutsXml(fit, at, first);
              var add = function (xml) { if (!xml) return; var node = doc.importNode(new DOMParser().parseFromString(xml, "application/xml").documentElement, true); if (old) old.parentNode.insertBefore(node, old); else tree.appendChild(node); };
              add(pic); add(call.xml);
              if (old) old.parentNode.removeChild(old);
              placed = call.xml ? GROUP : PICTURE;
              return { count: 1 };
            });
          });
        });
      }).then(function (res) {
        if (res === null || res === undefined) return;
        if (missing) { ST.toast(R.missText(), true); return; }
        if (!res.count) { ST.toast("Couldn't place the assembly.", true); return; }
        ST.toast("Placed the assembly. Its callouts are grouped, so the drawing and the callouts move apart.");
        if (!res.slideId || !ST.supports("1.5")) return;
        var slide = context.presentation.slides.getItem(res.slideId), shapes = slide.shapes;
        shapes.load("items/id,items/name");
        return context.sync().then(function () {
          var hit = shapes.items.filter(function (x) { return x.name === placed; })[0];
          if (hit) { slide.setSelectedShapes([hit.id]); return context.sync(); }
        }).catch(function () {});
      });
    });
  }

  // ---------- The builder dialog ----------
  function open() {
    if (!ST.needOffice()) return;
    if (!ST.require(Office.context.requirements.isSetSupported("DialogApi", "1.1"), "open the assembly builder", "DialogApi 1.1")) return;
    try { localStorage.setItem(STORE, JSON.stringify({ st: last(), pt: ST.state.asPt, font: ST.theme.fontsOf(ST.theme.cached()).body || "" })); } catch (e) { /* the dialog starts fresh */ }
    var url = location.href.replace(/[^/]*([?#].*)?$/, "") + "assembly.html?v=" + encodeURIComponent(ST.version || "");
    Office.context.ui.displayDialogAsync(url, { height: 88, width: 86, displayInIframe: false }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { ST.toast("The builder couldn't open: " + ST.reason(r.error), true); return; }
      dialog = r.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
        var msg = ST.readJson(arg.message, {});
        if (msg.type === "place" && msg.st) {
          ST.state.asLast = JSON.stringify(msg.st); if (msg.pt) ST.state.asPt = String(msg.pt); ST.save(); renderControls();
          close(); place(msg.st);
        } else if (msg.type === "close") close();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, function () { dialog = null; });
    });
  }
  function close() { if (dialog) { try { dialog.close(); } catch (e) { /* already closed */ } dialog = null; } }

  function renderControls() {
    ST.ui.mark($("asPt"), ST.state.asPt);
    ST.ui.mark($("asFit"), ST.state.asFit);
    var l = last();
    $("asPlace").disabled = !l;
    $("asStatus").textContent = l ? "Last assembly: " + l.layers.length + " layers, " + (l.type || "wall") + (l.view === "plan" ? ", plan" : ", section") : "Build an assembly, then it goes on the slide you're on.";
  }

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ST.ui.onSeg($("asPt"), function (v) { ST.state.asPt = v; ST.save(); renderControls(); });
    ST.ui.onSeg($("asFit"), function (v) { ST.state.asFit = v; ST.save(); renderControls(); });
    $("asOpen").addEventListener("click", open);
    $("asPlace").addEventListener("click", function () { place(last()); });
    ST.on("reset", renderControls);
    renderControls();
  }

  ST.registerTool({
    id: "assembly",
    title: "Assembly",
    icon: ICON,
    levels: [1],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Builds a wall, floor or roof section and places it with native, editable callouts.", steps: ["Click Open builder.", "Answer the questions, or edit the layers.", "Click Place on slide."] },
    build: build
  });

  // Exposed for testing only
  ST._assembly = { place: place, calloutsXml: calloutsXml, gridBox: gridBox };
})();
