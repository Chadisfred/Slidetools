/* The assembly builder, run in its own Office dialog (assembly.html) so the editor and the drawing have room.
   Guided questions or the layer editor on the left, the drawing on the right. Place on slide sends the assembly
   to the panel, which draws it on the slide (js/tools/assembly.js). Opened outside Office, it still works as a
   builder, and Place on slide says it needs PowerPoint. */
(function () {
  "use strict";

  var ST = window.ST, A = ST.assembly, L = ST.assemblyLib, $ = ST.$, esc = ST.esc;
  var STORE = "slideToolsAssembly", SHUT = "slideToolsAssemblyShelf";
  var SLIDE = { w: 960, h: 540, m: 36 };
  var SEGS = ["asLabels", "asUnits", "asView", "asSide", "asOut", "asPt"];
  // Line icons for the layer rows, drawn in currentColor like the panel icons
  var ICON = {
    grip: '<svg viewBox="0 0 10 16" width="10" height="16" fill="currentColor" aria-hidden="true"><circle cx="3" cy="4" r="1.2"/><circle cx="7" cy="4" r="1.2"/><circle cx="3" cy="8" r="1.2"/><circle cx="7" cy="8" r="1.2"/><circle cx="3" cy="12" r="1.2"/><circle cx="7" cy="12" r="1.2"/></svg>',
    up: '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 10l4-4 4 4"/></svg>',
    down: '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 6l4 4 4-4"/></svg>',
    x: '<svg viewBox="0 0 16 16" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" aria-hidden="true"><path d="M4.5 4.5l7 7M11.5 4.5l-7 7"/></svg>'
  };
  var KEYS = { asLabels: "labels", asUnits: "units", asView: "view", asSide: "side", asOut: "out", asPt: "pt", asStuds: "studs" };

  // A starter by its index, or -1 for New: the framing alone, ready for layers from the shelf
  function fresh(type, i) {
    var s = L.STARTS[type][i];
    var int = s ? !!s.int : !!(S && S.type === "wall" && type === "wall" && S.interior);
    return { type: type, start: i, layers: s ? s.L() : L.blank(type, int), interior: int, labels: "text", units: "both", sel: s ? -1 : 0 };
  }
  // Settings that stay when the type or the starter changes
  function keep(o) { return Object.assign(o, { labels: S.labels, units: S.units, view: S.view, side: S.side, out: S.out, pt: S.pt, brk: S.brk, fast: S.fast, colour: S.colour, font: S.font, studs: S.studs, mode: "edit", A: S.A, step: S.step }); }

  var shelfColour = false;
  var opened = ST.readJson(localStorage.getItem(STORE), {});
  var S = opened.st && opened.st.layers ? Object.assign({ mode: "edit", A: {}, step: 0 }, opened.st) : Object.assign(fresh("wall", 0), { mode: "guide", A: {}, step: 0 });
  if (opened.pt) S.pt = String(opened.pt);
  S.font = opened.font || ""; // the deck's body font, for text in the preview

  // ---------- Undo ----------
  var past = [], future = [], lastPush = 0;
  function save(force) { var n = Date.now(); if (force || n - lastPush > 900) { past.push(JSON.stringify(S)); if (past.length > 80) past.shift(); future.length = 0; } lastPush = n; }
  function undo() { if (!past.length) return; future.push(JSON.stringify(S)); S = ST.readJson(past.pop(), S); render(); }
  function redo() { if (!future.length) return; past.push(JSON.stringify(S)); S = ST.readJson(future.pop(), S); render(); }

  // ---------- Guided mode ----------
  function applyGuide() { S.type = L.typeOf(S.A); S.layers = L.build(S.A); S.interior = S.A.kind === "int"; S.sel = -1; S.start = -1; }
  function pickName(q, a) { return (q.o(a).filter(function (o) { return o.v === a[q.k]; })[0] || {}).n || ""; }
  var lastStep = -1;
  function guideHtml() {
    var qs = L.active(S.A), n = qs.length, st = Math.min(S.step, n);
    var chips = qs.slice(0, st).map(function (q, i) { return '<button data-jump="' + i + '" title="Change this answer">' + esc(pickName(q, S.A)) + "</button>"; }).join("");
    var body;
    if (st >= n) {
      body = '<div class="as-done"><div class="as-q">Your assembly is ready</div><div class="as-step">Fine tune layers, thicknesses and labels in the editor, or place it now.</div>' +
        '<div class="as-nav"><button class="btn primary" data-nav="edit">Fine tune in the editor</button><button class="btn" data-nav="back">Back</button><button class="btn" data-nav="restart">Start over</button></div></div>';
    } else {
      var q = qs[st], qt = typeof q.q === "function" ? q.q(S.A) : q.q;
      body = '<div class="as-step">Question ' + (st + 1) + " of " + n + '</div><div class="as-q">' + esc(qt) + '</div><div class="as-opts">' +
        q.o(S.A).map(function (o, i) {
          return '<button class="as-opt' + (S.A[q.k] === o.v ? " on" : "") + '" data-pick="' + esc(o.v) + '">' + (o.m ? A.swatch(o.m, S.colour) : "<span></span>") + "<span><b>" + esc(o.n) + "</b>" + (o.d ? "<small>" + esc(o.d) + "</small>" : "") + "</span><kbd>" + (i + 1) + "</kbd></button>";
        }).join("") + "</div>" +
        '<div class="as-nav">' + (st ? '<button class="btn" data-nav="back">Back</button>' : "") + '<button class="btn" data-nav="next" title="Keep the highlighted answer">Next</button><span class="as-fill"></span><button class="btn" data-nav="edit">Skip to the editor</button></div>';
    }
    return '<div class="as-sum">' + chips + "</div>" + body;
  }
  function guideGo(act) {
    var qs = L.active(S.A), st = Math.min(S.step, qs.length);
    if (act === "back") S.step = Math.max(0, st - 1);
    else if (act === "next") S.step = st + 1;
    else if (act === "edit") { S.mode = "edit"; S.step = qs.length; }
    else if (act === "restart") { S.A = L.settle({}); S.step = 0; applyGuide(); }
    render();
  }
  function guidePick(v) {
    var qs = L.active(S.A), st = Math.min(S.step, qs.length), q = qs[st];
    if (!q) return;
    save(true);
    // A changed answer resets the questions after it, so their defaults fit the new answer (an interior wall gets
    // interior studs and batts, not the sizes left over from an exterior wall)
    if (S.A[q.k] !== v) L.QS.slice(L.QS.indexOf(q) + 1).forEach(function (x) { delete S.A[x.k]; });
    S.A[q.k] = v; S.A = L.settle(S.A); applyGuide(); S.step = st + 1; render();
  }

  // ---------- Drawing ----------
  // The drawing at detail scale, or laid out on a 16:9 slide with the callouts at the chosen size
  function sheetHtml() {
    // Both layouts preview on a 16:9 slide, as they will be placed
    var t = A.fit(S, SLIDE.w - 2 * SLIDE.m, SLIDE.h - 2 * SLIDE.m, +S.pt || 14);
    var svg = S.out === "drawing" ? A.draw(S, true) : A.draw(Object.assign({}, S, { ks: t.ks }), true), ox = (SLIDE.w - t.w) / 2, oy = (SLIDE.h - t.h) / 2;
    var inner = svg.replace(/^<svg /, '<svg x="' + ox.toFixed(2) + '" y="' + oy.toFixed(2) + '" ').replace(/ width="[\d.]+" height="[\d.]+"/, ' width="' + t.w.toFixed(2) + '" height="' + t.h.toFixed(2) + '"');
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + SLIDE.w + " " + SLIDE.h + '"><rect width="' + SLIDE.w + '" height="' + SLIDE.h + '" fill="#fff"/>' + inner +
      '<rect x="' + SLIDE.m + '" y="' + SLIDE.m + '" width="' + (SLIDE.w - 2 * SLIDE.m) + '" height="' + (SLIDE.h - 2 * SLIDE.m) + '" fill="none" stroke="#C9CDD6" stroke-dasharray="4 4" stroke-width="0.6"/></svg>';
  }

  // ---------- The editor ----------
  function markSeg(id, v) { Array.prototype.forEach.call($(id).querySelectorAll("button"), function (b) { b.classList.toggle("on", b.getAttribute("data-v") === String(v)); }); }
  // A section heading. Clicking it picks where the next shelf layer goes: at = the index it is inserted at
  function sec(t, h, at) {
    var on = S.sel < 0 && S.ins === at ? " on" : "";
    return '<div class="as-sec' + on + '" data-ins="' + at + '" role="button" tabindex="0" title="Add the next layer from the shelf here">' + esc(t) + "<small>" + esc(h) + "</small></div>";
  }
  function empty() { return '<div class="as-empty">Nothing here yet. Click the heading, then pick a layer from the shelf.</div>'; }
  function render() {
    markSeg("asMode", S.mode);
    var k = function (t) { return "<kbd>" + t + "</kbd>"; };
    $("asHint").innerHTML = (S.mode === "guide" ? "<span>" + k("1") + " to " + k("9") + " pick</span> <span>" + k("Enter") + " next</span> <span>" + k("Backspace") + " back</span> " :
      "<span>Click a layer to select it</span> <span>" + k("Alt+Up") + " " + k("Alt+Down") + " reorder</span> <span>" + k("Ctrl+Z") + " undo</span> ") +
      '<span class="as-note">Starters follow the ROCKWOOL details. Check each project.</span>';
    $("asGuide").hidden = S.mode !== "guide"; $("asEd").hidden = S.mode === "guide"; $("asType").hidden = S.mode === "guide";
    if (S.mode === "guide") {
      $("asGuide").innerHTML = guideHtml();
      // A new question arrives from the side you are heading to
      $("asGuide").className = lastStep < 0 || S.step === lastStep ? "" : S.step > lastStep ? "slide-in" : "slide-in back";
      lastStep = S.step;
    }
    S.view = S.view || "section"; S.out = S.out || "slide"; S.pt = S.pt || "14"; S.side = S.side || "right";
    markSeg("asType", S.type);
    SEGS.forEach(function (id) { markSeg(id, S[KEYS[id]] || ""); });
    $("asStuds").value = String(S.studs || 4);
    // Kept in place and greyed when not used, so switching views never moves the toolbar
    $("asStuds").disabled = S.view !== "plan" || S.type === "roof";
    $("asBrk").classList.toggle("on", !!S.brk); $("asBrk").setAttribute("aria-pressed", S.brk ? "true" : "false");
    $("asFast").classList.toggle("on", S.fast !== false); $("asFast").setAttribute("aria-pressed", S.fast !== false ? "true" : "false");
    $("asColour").classList.toggle("on", !!S.colour); $("asColour").setAttribute("aria-pressed", S.colour ? "true" : "false");
    // The shelf is drawn once: its swatches are redrawn only when the colour switch changes (undo included)
    if (shelfColour !== !!S.colour) {
      shelfColour = !!S.colour;
      Array.prototype.forEach.call($("asShelf").querySelectorAll(".as-mat"), function (el) { el.querySelector(".as-sw").outerHTML = A.swatch(el.getAttribute("data-add"), S.colour); });
    }
    $("asPt").hidden = S.out !== "slide";
    $("asView").hidden = S.type === "roof"; $("asView").querySelector('[data-v="plan"]').textContent = S.type === "floor" ? "Across joists" : "Plan";
    $("asWall").hidden = S.type !== "wall"; markSeg("asWall", S.interior ? "int" : "ext");
    $("asSide").hidden = S.type !== "wall"; $("asSideLabel").textContent = S.interior ? "Side 1" : "Exterior";
    drawStarts();
    // The list reads in three parts: one side back to the framing, the framed cavity, the other side
    var cr = A.coreRange(S.layers), c0 = cr[0], c1 = cr[1], cf = cr[2];
    var nm = S.type === "wall" ? (S.interior ? ["Side 1", "Side 2"] : ["Exterior", "Interior"]) : S.type === "floor" ? ["Top", "Bottom"] : ["Exterior", "Interior"];
    var hint = S.type === "wall" ? (S.interior ? ["back to the studs", "from the studs into the room"] : ["everything back to the studs", "from the studs into the room"]) : S.type === "floor" ? ["down to the joists", "from the joists to the ceiling"] : ["down to the rafters", "from the rafters into the room"];
    var cav = S.type === "wall" ? "Stud cavity" : S.type === "floor" ? "Joist cavity" : "Rafter cavity";
    $("asEndA").hidden = $("asEndB").hidden = c0 >= 0;
    $("asEndA").textContent = nm[0]; $("asEndB").textContent = nm[1];
    var ae = document.activeElement, focus = ae && ae.getAttribute && ae.getAttribute("data-f") && ae.closest(".as-row") ? [ae.closest(".as-row").getAttribute("data-i"), ae.getAttribute("data-f"), ae.selectionStart] : null;
    $("asRows").innerHTML = S.layers.map(function (l, i) {
      var m = L.M[l.m], thin = A.soft(m.k) && m.k !== "gap";
      var head = c0 < 0 ? "" : (i === 0 ? sec(nm[0], hint[0], 0) + (c0 === 0 ? empty() : "") : "") + (i === c0 ? sec(cav, S.type === "wall" ? "studs, size and spacing, insulation" : "framing and insulation", "c") : "") + (i === c1 + 1 ? sec(nm[1], hint[1], c1 + 1) : "");
      var on = i === S.sel ? " on" : "";
      var row = '<div class="as-row' + on + '" data-i="' + i + '" draggable="true"><span class="as-grip" title="Drag to reorder">' + ICON.grip + '</span>' + A.swatch(l.m, S.colour) +
        '<textarea rows="1" data-f="text" title="' + esc(l.text) + '" placeholder="' + (i > 0 ? "Shares the callout above" : "Label") + '" aria-label="Label for layer ' + (i + 1) + '">' + esc(l.text) + '</textarea>' +
        '<input class="as-th" data-f="t" value="' + (thin ? "" : esc(A.inch(l.t).replace('"', ""))) + '" ' + (thin ? 'disabled placeholder="line"' : "") + ' aria-label="Thickness in inches or mm">' +
        '<span class="as-mv"><button data-mv="-1" title="Move this layer up" aria-label="Move layer ' + (i + 1) + ' up"' + (i === 0 ? " disabled" : "") + '>' + ICON.up + '</button>' +
        '<button data-mv="1" title="Move this layer down" aria-label="Move layer ' + (i + 1) + ' down"' + (i === S.layers.length - 1 ? " disabled" : "") + '>' + ICON.down + '</button></span>' +
        '<button class="as-x" data-del title="Remove this layer" aria-label="Remove layer ' + (i + 1) + '">' + ICON.x + '</button></div>';
      var frame = l.frame !== undefined || (i === cf && m.k !== "joist") ? '<div class="as-row as-sub' + on + '" data-i="' + i + '"><span></span><span></span><input data-f="frame" value="' + esc(l.frame || "") + '" aria-label="Framing for layer ' + (i + 1) + '" placeholder="' +
        (S.type === "wall" ? "Studs, size and spacing, e.g. 2x6 wood studs @ 16&quot; o.c." : "Framing, e.g. 2x10 joists @ 16&quot; o.c.") + '"><span></span><span></span><span></span></div>' + picksHtml(l, i) : spHtml(l, i);
      return head + row + frame;
    }).join("") + (c0 >= 0 && c1 === S.layers.length - 1 ? sec(nm[1], hint[1], c1 + 1) + empty() : "");
    if (focus && focus[0] !== null) {
      var el = $("asRows").querySelector('.as-row[data-i="' + focus[0] + '"] [data-f="' + focus[1] + '"]');
      if (el) { el.focus(); try { el.setSelectionRange(focus[2], focus[2]); } catch (e) { /* not a text field */ } }
    }
    $("asSheet").classList.add("full");
    drawSheet();
  }
  // Rows that were moved travel from their old place to the new one
  function glide(i, to) {
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    var rows = $("asRows").querySelectorAll(".as-row:not(.as-sub)"), a = rows[i], b = rows[to];
    if (!a || !b || !b.animate) return;
    var dy = a.getBoundingClientRect().top - b.getBoundingClientRect().top;
    [[b, dy], [a, -dy]].forEach(function (p) { p[0].animate([{ transform: "translateY(" + p[1] + "px)" }, { transform: "none" }], { duration: 280, easing: "cubic-bezier(0.22, 1, 0.36, 1)" }); });
  }
  function drawStarts() {
    // An edited assembly is no starter, so every starter, New included, can be picked again
    var isNew = S.start === -1 && JSON.stringify(S.layers) === JSON.stringify(L.blank(S.type, S.interior));
    $("asStarts").innerHTML = (S.start === -1 && !isNew ? '<option value="" selected>Your own assembly</option>' : "") +
      '<option value="-1"' + (isNew ? " selected" : "") + ">New, framing only</option>" +
      L.STARTS[S.type].map(function (s, i) { return '<option value="' + i + '"' + (i === S.start ? " selected" : "") + ">" + esc(s.n) + "</option>"; }).join("");
  }
  function drawSheet() { $("asSheet").innerHTML = sheetHtml(); light(lit); }
  // Pointing at a layer picks it out in the drawing, and it stays so when the drawing changes
  var lit = null;
  function light(i) {
    lit = i;
    var sheet = $("asSheet");
    sheet.classList.toggle("focus", i !== null && !!sheet.querySelector('[data-i="' + i + '"]'));
    Array.prototype.forEach.call(sheet.querySelectorAll("[data-i]"), function (p) { p.classList.toggle("lit", p.getAttribute("data-i") === i); });
  }
  // Framing picks under the cavity row: material, type, size and spacing, as the guided questions ask them
  function picksHtml(l, i) {
    var A = L.frameAnswers(l, S.type, S.interior);
    return '<div class="as-picks" data-i="' + i + '">' + L.framePicks(A).map(function (p) {
      // Spacing is one click: buttons rather than a list
      if (p.k === "oc") return ocHtml(p.o.map(function (o) { return o.v; }), p.v, "On center spacing", "oc");
      return '<label><span>' + esc(p.q.replace(/\?$/, "")) + '</span><select data-pick="' + p.k + '" aria-label="' + esc(p.q) + '">' + p.o.map(function (o) {
        return '<option value="' + esc(o.v) + '"' + (o.v === p.v ? " selected" : "") + ">" + esc(o.n) + "</option>";
      }).join("") + "</select></label>";
    }).join("") + "</div>";
  }
  // Moves layer i to index to, then puts focus back on the same control of the moved row
  function move(i, to, keepFocus) {
    if (to < 0 || to >= S.layers.length || to === i) return;
    edit(function () { var l = S.layers.splice(i, 1)[0]; S.layers.splice(to, 0, l); S.sel = to; });
    glide(i, to);
    var el = keepFocus && $("asRows").querySelector('.as-row[data-i="' + to + '"] ' + keepFocus);
    if (el && el.disabled) el = $("asRows").querySelector('.as-row[data-i="' + to + '"] [data-mv]:not([disabled])');
    if (el) el.focus();
  }
  // A heading click: the cavity heading selects the framed layer, the others mark where the next layer goes
  function pickHead(hd) {
    var at = hd.getAttribute("data-ins");
    if (at === "c") { S.sel = A.coreRange(S.layers)[2]; S.ins = null; } else { S.sel = -1; S.ins = +at; }
    render();
    var el = $("asRows").querySelector('[data-ins="' + at + '"]'); if (el) el.focus();
  }
  // On center spacing as a row of buttons. k "oc" answers the framing question, k "sp" sets a layer's own spacing
  function ocHtml(vals, cur, label, k) {
    return '<label><span>' + esc(label) + '</span><span class="as-seg as-oc" role="group" aria-label="' + esc(label) + '">' + vals.map(function (v) {
      return '<button data-' + k + '="' + esc(v) + '" class="' + (String(cur) === String(v) ? "on" : "") + '" aria-pressed="' + (String(cur) === String(v)) + '">' + esc(v) + "&quot;</button>";
    }).join("") + "</span></label>";
  }
  // Joists drawn in the layer itself, and resilient channels, keep their spacing on the layer
  function spHtml(l, i) {
    var k = L.M[l.m].k;
    if (k !== "joist" && k !== "rc") return "";
    return '<div class="as-picks" data-i="' + i + '">' + ocHtml(k === "rc" ? ["12", "16", "24"] : ["12", "16", "19.2", "24"], l.sp || L.M[l.m].sp, k === "rc" ? "Channel spacing" : "Joist spacing", "sp") + "</div>";
  }
  function edit(fn) { save(true); fn(); S.start = -1; render(); }
  function picked(e, attr) { var b = e.target.closest("[" + attr + "]"); return b ? b.getAttribute(attr) : null; }

  function say(t) { $("asMsg").textContent = t; setTimeout(function () { if ($("asMsg").textContent === t) $("asMsg").textContent = ""; }, 3500); }
  function placeOnSlide() {
    var st = Object.assign({}, S, { sel: -1 });
    if (!(window.Office && Office.context && Office.context.ui && Office.context.ui.messageParent)) { say("Open the builder from the Assembly tool in PowerPoint to place it."); return; }
    Office.context.ui.messageParent(JSON.stringify({ type: "place", st: st, pt: S.pt }));
  }

  function wire() {
    var groups = [];
    L.LIB.forEach(function (m) { if (groups.indexOf(m.g) < 0) groups.push(m.g); });
    // Each material group folds away, and stays folded the next time the builder opens
    var shut = ST.readJson(localStorage.getItem(SHUT), []);
    $("asShelf").innerHTML = '<div class="as-grp"><h2>Add below the selected layer or the clicked heading</h2></div>' + groups.map(function (g) {
      var n = L.LIB.filter(function (m) { return m.g === g; });
      return '<details class="as-grp" data-g="' + esc(g) + '"' + (shut.indexOf(g) < 0 ? " open" : "") + '><summary>' + esc(g) + ' <small>' + n.length + '</small></summary><div class="as-shelf">' + n.map(function (m) {
        return '<button class="as-mat" data-add="' + m.id + '" title="Add ' + esc(m.n) + '">' + A.swatch(m.id, S.colour) + "<span>" + esc(m.n) + "</span></button>";
      }).join("") + "</div></details>";
    }).join("");
    $("asShelf").addEventListener("toggle", function () {
      var s2 = Array.prototype.filter.call($("asShelf").querySelectorAll("details"), function (d) { return !d.open; }).map(function (d) { return d.getAttribute("data-g"); });
      try { localStorage.setItem(SHUT, JSON.stringify(s2)); } catch (e) { /* storage full or blocked */ }
    }, true);
    document.body.insertAdjacentHTML("afterbegin", '<svg width="0" height="0" style="position:absolute"><defs>' + A.defs(0) + "</defs></svg>");

    $("asType").addEventListener("click", function (e) { var v = picked(e, "data-v"); if (!v || v === S.type) return; save(true); S = keep(fresh(v, 0)); render(); });
    SEGS.forEach(function (id) { $(id).addEventListener("click", function (e) { var v = picked(e, "data-v"); if (!v) return; save(true); S[KEYS[id]] = v; render(); }); });
    $("asStuds").addEventListener("change", function () { save(true); S.studs = $("asStuds").value; render(); });
    $("asBrk").addEventListener("click", function () { save(true); S.brk = !S.brk; render(); });
    $("asFast").addEventListener("click", function () { save(true); S.fast = S.fast === false; render(); });
    $("asColour").addEventListener("click", function () { save(true); S.colour = !S.colour; render(); });
    $("asStarts").addEventListener("change", function () { var i = $("asStarts").value; if (i === "") return; save(true); S = keep(fresh(S.type, +i)); render(); });
    // A layer goes below the selected one, or where a heading was clicked. Insulation picked with the framed cavity
    // selected goes between the studs or joists instead
    $("asShelf").addEventListener("click", function (e) {
      var id = picked(e, "data-add"); if (!id) return;
      edit(function () {
        var l = S.layers[S.sel];
        if (l && (l.fx || String(l.frame || "").trim()) && L.M[id].k === "batt") { S.sel = L.fillCavity(S.layers, S.sel, id, S.type); return; }
        var at = S.sel >= 0 ? S.sel + 1 : typeof S.ins === "number" ? S.ins : S.layers.length;
        S.layers.splice(at, 0, L.Ly(id)); S.sel = at; S.ins = null;
      });
    });
    $("asWall").addEventListener("click", function (e) { var v = picked(e, "data-v"); if (!v || (v === "int") === !!S.interior) return; save(true); S.interior = v === "int";
      // A new assembly with nothing added yet takes the framing that suits the wall type
      if (!S.layers.some(function (l) { return l.m !== "gap" || !l.fx; })) { S.layers = L.blank("wall", S.interior); S.sel = 0; }
      S.start = -1; render(); });
    var rows = $("asRows");
    rows.addEventListener("click", function (e) {
      var hd = e.target.closest("[data-ins]");
      if (hd) { pickHead(hd); return; }
      var ob = e.target.closest("[data-oc],[data-sp]");
      if (ob) {
        var j = +ob.closest("[data-i]").getAttribute("data-i");
        edit(function () {
          if (ob.hasAttribute("data-oc")) L.setFrame(S.layers, j, S.type, S.interior, "oc", ob.getAttribute("data-oc"));
          else { var ly = S.layers[j], v = ob.getAttribute("data-sp"); ly.sp = +v; ly.text = String(ly.text || "").replace(/@\s*[\d.]+"\s*o\.c\./, "@ " + v + '" o.c.'); }
          S.sel = j;
        });
        return;
      }
      var row = e.target.closest(".as-row"); if (!row) return;
      var i = +row.getAttribute("data-i");
      S.ins = null;
      var mv = e.target.closest("[data-mv]");
      if (mv) { move(i, i + +mv.getAttribute("data-mv"), "[data-mv=\"" + mv.getAttribute("data-mv") + "\"]"); return; }
      if (e.target.closest("[data-del]")) { edit(function () { S.layers.splice(i, 1); S.sel = Math.min(S.sel, S.layers.length - 1); }); return; }
      if (S.sel !== i) { S.sel = i; render(); }
    });
    rows.addEventListener("keydown", function (e) { if (e.key === "Enter" && e.target.getAttribute("data-f") === "text") { e.preventDefault(); return; } var hd = e.target.closest && e.target.closest("[data-ins]"); if (hd && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); pickHead(hd); } });
    rows.addEventListener("change", function (e) {
      var k = e.target.getAttribute("data-pick");
      if (!k) return;
      var i = +e.target.closest("[data-i]").getAttribute("data-i");
      edit(function () { L.setFrame(S.layers, i, S.type, S.interior, k, e.target.value); S.sel = i; });
    });
    rows.addEventListener("input", function (e) {
      var row = e.target.closest(".as-row"), fld = e.target.getAttribute("data-f");
      if (!row || !fld) return;
      var i = +row.getAttribute("data-i");
      if (fld === "t") { var v = A.parseLen(e.target.value); if (v === null || v <= 0) return; save(); S.layers[i].t = Math.min(v, 24); }
      else if (fld === "frame") { save(); var l = S.layers[i]; l.frame = e.target.value; if (l.fx) l.fx = Object.assign({}, l.fx, A.parseFrame(l.frame) || {}); delete l.fa; }
      else {
        // Names wrap in the list but stay one line, as pasted text may hold line breaks
        if (/[\r\n]/.test(e.target.value)) e.target.value = e.target.value.replace(/\s*[\r\n]+\s*/g, " ");
        save(); S.layers[i].text = e.target.value;
      }
      S.sel = i; S.start = -1; drawStarts(); drawSheet();
      Array.prototype.forEach.call(rows.children, function (r) { r.classList.toggle("on", +r.getAttribute("data-i") === i); });
    });
    rows.addEventListener("focusin", function (e) {
      // Typing in a thickness replaces it, so 3/4 typed over ½ reads as ¾
      if (e.target.getAttribute && e.target.getAttribute("data-f") === "t") setTimeout(function () { try { e.target.select(); } catch (x) { /* not a text field */ } }, 0);
      var r = e.target.closest("[data-i]");
      if (!r || +r.getAttribute("data-i") === S.sel) return;
      S.sel = +r.getAttribute("data-i");
      Array.prototype.forEach.call(rows.children, function (x) { x.classList.toggle("on", +x.getAttribute("data-i") === S.sel); });
      drawSheet();
    });
    rows.addEventListener("focusout", function (e) { if (e.target.getAttribute("data-f") === "t") setTimeout(function () { if (!rows.contains(document.activeElement)) render(); }, 0); });
    document.addEventListener("pointerover", function (e) {
      if (e.pointerType === "touch") return;
      var h = e.target.closest && e.target.closest("#asRows [data-i], #asSheet [data-i]"); light(h ? h.getAttribute("data-i") : null);
    });
    document.documentElement.addEventListener("pointerleave", function () { light(null); });
    var dragFrom = -1;
    rows.addEventListener("dragstart", function (e) { var r = e.target.closest(".as-row"); if (!r) return; dragFrom = +r.getAttribute("data-i"); e.dataTransfer.effectAllowed = "move"; e.dataTransfer.setData("text/plain", "" + dragFrom); });
    rows.addEventListener("dragover", function (e) { var r = e.target.closest(".as-row"); if (!r || dragFrom < 0) return; e.preventDefault(); Array.prototype.forEach.call(rows.children, function (x) { x.classList.toggle("drop", x === r); }); });
    rows.addEventListener("drop", function (e) {
      var r = e.target.closest(".as-row"); if (!r || dragFrom < 0) return;
      e.preventDefault();
      var to = +r.getAttribute("data-i"), from = dragFrom; dragFrom = -1;
      if (to === from) { render(); return; }
      edit(function () { var l = S.layers.splice(from, 1)[0]; S.layers.splice(to, 0, l); S.sel = to; });
    });
    rows.addEventListener("dragend", function () { dragFrom = -1; Array.prototype.forEach.call(rows.children, function (x) { x.classList.remove("drop"); }); });
    $("asSheet").addEventListener("click", function (e) { var p = e.target.closest("[data-i]"); S.sel = p ? +p.getAttribute("data-i") : -1; render(); });
    $("asMode").addEventListener("click", function (e) { var v = picked(e, "data-v"); if (!v || v === S.mode) return; save(true); S.mode = v; if (v === "guide") { S.A = L.settle(S.A || {}); applyGuide(); } render(); });
    $("asGuide").addEventListener("click", function (e) {
      var p = picked(e, "data-pick"), j = picked(e, "data-jump"), nv = picked(e, "data-nav");
      if (p !== null) guidePick(p); else if (j !== null) { S.step = +j; render(); } else if (nv) guideGo(nv);
    });
    $("asPlace").addEventListener("click", placeOnSlide);
    $("asCancel").addEventListener("click", function () { if (window.Office && Office.context && Office.context.ui && Office.context.ui.messageParent) Office.context.ui.messageParent(JSON.stringify({ type: "close" })); else window.close(); });
    window.addEventListener("keydown", function (e) {
      var inField = /INPUT|TEXTAREA/.test(document.activeElement.tagName), mod = e.ctrlKey || e.metaKey;
      var inMenu = document.activeElement.tagName === "SELECT"; // Alt+Down opens a menu there
      if (S.mode === "guide" && !inField && !mod && !e.altKey) {
        var qs = L.active(S.A), q = qs[Math.min(S.step, qs.length)];
        if (q && /^[1-9]$/.test(e.key)) { var o = q.o(S.A)[+e.key - 1]; if (o) { e.preventDefault(); guidePick(o.v); } return; }
        if (e.key === "Enter" && !/BUTTON/.test(document.activeElement.tagName)) { e.preventDefault(); guideGo(q ? "next" : "edit"); return; }
        if (e.key === "Backspace") { e.preventDefault(); guideGo("back"); return; }
      }
      if (mod && e.key.toLowerCase() === "z" && !inField) { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
      if (mod && e.key.toLowerCase() === "y" && !inField) { e.preventDefault(); redo(); }
      // Alt+Up and Alt+Down move the selected layer, so the list can be reordered without dragging
      if (e.altKey && !mod && !inMenu && (e.key === "ArrowUp" || e.key === "ArrowDown") && S.mode !== "guide" && S.sel >= 0) {
        var f = document.activeElement && document.activeElement.getAttribute("data-f");
        e.preventDefault();
        move(S.sel, S.sel + (e.key === "ArrowUp" ? -1 : 1), f && '[data-f="' + f + '"]');
      }
      if ((e.key === "Delete" || e.key === "Backspace") && !inField && !inMenu && S.sel >= 0 && S.mode !== "guide") { e.preventDefault(); edit(function () { S.layers.splice(S.sel, 1); S.sel = Math.min(S.sel, S.layers.length - 1); }); }
    });
  }

  function start() {
    wire();
    if (S.mode === "guide" && S.step === 0) { S.A = L.settle(S.A || {}); applyGuide(); }
    render();
  }
  if (window.Office && Office.onReady) Office.onReady(function () { start(); });
  else start();

  // Exposed for testing only
  ST._assemblyDialog = { state: function () { return S; }, load: function (a) { save(true); S.A = L.settle(a); applyGuide(); S.mode = "edit"; render(); }, render: render };
})();
