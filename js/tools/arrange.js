/* Position tool (id "arrange"): align, distribute with exact gaps, tidy, nudge, swap, and copy
   and paste position and size. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$;

  var defaults = { arrGap: "g", arrAlignTo: "selection", arrNudge: "g", pasteWhat: "both", pasteAnchor: 0 };
  ST.addDefaults(defaults);

  var ANCHOR_NAMES = ["top left", "top", "top right", "left", "centre", "right", "bottom left", "bottom", "bottom right"];
  var copied = null; // { left, top, width, height, turned } of the box you see, in points, for this session only

  // Lucide icon "align-start-vertical" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="9" height="6" x="6" y="14" rx="2" /><rect width="16" height="6" x="6" y="4" rx="2" /><path d="M2 2v20" /></svg>';

  function svg(paths) { return '<svg viewBox="0 0 16 16" fill="currentColor">' + paths + "</svg>"; }
  function hint(id) { return ST.shortcuts ? ST.shortcuts.hint(id) : ""; }
  var ALIGN = [
    ["left", "Align left", svg('<rect x="1.5" y="1" width="1.4" height="14" rx="0.7"/><rect x="4" y="3" width="9" height="3.5" rx="1"/><rect x="4" y="9.5" width="5.5" height="3.5" rx="1"/>')],
    ["centre", "Align centres", svg('<rect x="7.3" y="1" width="1.4" height="14" rx="0.7"/><rect x="3" y="3" width="10" height="3.5" rx="1" opacity="0.85"/><rect x="5" y="9.5" width="6" height="3.5" rx="1" opacity="0.85"/>')],
    ["right", "Align right", svg('<rect x="13.1" y="1" width="1.4" height="14" rx="0.7"/><rect x="3" y="3" width="9" height="3.5" rx="1"/><rect x="6.5" y="9.5" width="5.5" height="3.5" rx="1"/>')],
    ["top", "Align top", svg('<rect x="1" y="1.5" width="14" height="1.4" rx="0.7"/><rect x="3" y="4" width="3.5" height="9" rx="1"/><rect x="9.5" y="4" width="3.5" height="5.5" rx="1"/>')],
    ["middle", "Align middles", svg('<rect x="1" y="7.3" width="14" height="1.4" rx="0.7"/><rect x="3" y="3" width="3.5" height="10" rx="1" opacity="0.85"/><rect x="9.5" y="5" width="3.5" height="6" rx="1" opacity="0.85"/>')],
    ["bottom", "Align bottom", svg('<rect x="1" y="13.1" width="14" height="1.4" rx="0.7"/><rect x="3" y="3" width="3.5" height="9" rx="1"/><rect x="9.5" y="6.5" width="3.5" height="5.5" rx="1"/>')]
  ];

  var MARKUP =
    '<div class="group-label">Align</div>' +
    '<div class="icon-row" id="arrAlign"></div>' +
    '<div data-min="2"><div class="sublabel">Align to</div></div>' +
    '<div class="seg seg3" id="arrAlignTo" data-min="2"></div>' +
    '<div class="group-label label-row">Distribute' + ST.info("Across and Down place shapes one after another with exactly this gap. Even gaps keeps the outer shapes still and shares the space. Tidy lines up a rough layout in rows and columns with this gap, without resizing.", "About distribute") + '</div>' +
    '<div class="inline"><label class="field">Gap between shapes<input type="text" id="arrGap" placeholder="e.g. g"></label>' +
      '<div class="pair"><button class="btn small" id="arrDistH" title="Place shapes left to right with this gap">Across</button><button class="btn small" id="arrDistV" title="Place shapes top to bottom with this gap">Down</button></div></div>' +
    '<div class="calc" id="arrGapCalc" data-min="2"></div>' +
    '<div class="btn-row" data-min="2"><button class="btn small" id="arrSpreadH" title="Equal gaps, keeping the outer shapes where they are">Even gaps across</button><button class="btn small" id="arrSpreadV" title="Equal gaps, keeping the outer shapes where they are">Even gaps down</button></div>' +
    '<button class="btn small" id="arrTidy" title="Line up rows and columns with this gap">Tidy rows and columns</button>' +
    '<div class="group-label">Move</div>' +
    '<div class="nudge-row">' +
      '<label class="field">Nudge by<input type="text" id="arrNudge" placeholder="e.g. g"></label>' +
      '<div class="nudge-pad" id="arrNudgePad"><button class="btn small" data-nudge="-1,0" title="Nudge left' + hint("NudgeLeft") + '">&larr;</button><button class="btn small" data-nudge="0,-1" title="Nudge up' + hint("NudgeUp") + '">&uarr;</button><button class="btn small" data-nudge="0,1" title="Nudge down' + hint("NudgeDown") + '">&darr;</button><button class="btn small" data-nudge="1,0" title="Nudge right' + hint("NudgeRight") + '">&rarr;</button></div>' +
    '</div>' +
    '<button class="btn small" id="arrSwap" data-min="3" title="Swap the positions of two selected shapes">Swap two shapes</button>' +
    '<div class="group-label">Copy and paste position</div>' +
    '<div class="btn-row"><button class="btn small" id="posCopy" title="Remember the first selected shape\'s position and size">Copy</button><button class="btn small" id="posPaste" title="Apply the copied position and size to the selected shapes" disabled>Paste</button></div>' +
    '<div class="seg seg3" id="pasteWhat"></div>' +
    '<div class="anchor-row" data-min="2"><span class="label-row">Paste from&nbsp;<b id="pasteAnchorName"></b>' + ST.info("The point that lines up with the copied shape when sizes differ.", "About paste from") + '</span><div class="anchor" id="pasteAnchor"></div></div>' +
    '<div class="help" id="posCopied">Nothing copied yet</div>';

  // ---------- Helpers ----------
  function box(items) {
    var l = Infinity, t = Infinity, r = -Infinity, b = -Infinity;
    items.forEach(function (s) { l = Math.min(l, s.left); t = Math.min(t, s.top); r = Math.max(r, s.left + s.width); b = Math.max(b, s.top + s.height); });
    return { left: l, top: t, width: r - l, height: b - t };
  }
  function areaBox() {
    var g = ST.calculate();
    return { left: g.left * PT, top: g.top * PT, width: g.maxW * PT, height: g.maxH * PT };
  }
  function amount(key) {
    ST.calculate();
    var v = ST.evalLength(ST.state[key], ST.formulaVars(), null);
    return v === null ? null : v * PT;
  }

  // Like ST.withSelection, but each shape is the box you see: a quarter turn swaps width and
  // height, and Measure to the outline adds the outline. ST.edges.wrap reads id and name too, and
  // PowerPoint throws on a property that wasn't loaded.
  function withBoxes(task, emptyMessage) {
    ST.withSelection(ST.edges.props(["id", "name", "type", "left", "top", "width", "height"]), function (context, all) {
      return ST.edges.wrap(context, all, null, { turns: true }).then(function (items) { return task(context, items); });
    }, emptyMessage);
  }

  // ---------- Align ----------
  function align(edge) {
    withBoxes(function (context, items) {
      var mode = ST.state.arrAlignTo, ref, movers = items, note = "";
      if (mode === "area" || (mode === "selection" && items.length === 1)) {
        ref = areaBox();
        if (mode === "selection") note = " One shape, so it was aligned to the grid area.";
      } else if (mode === "key") {
        if (items.length < 2) { ST.toast("Select at least two shapes to align to the largest one.", true); return; }
        var key = items.reduce(function (a, s) { return s.width * s.height > a.width * a.height ? s : a; });
        ref = { left: key.left, top: key.top, width: key.width, height: key.height };
        movers = items.filter(function (s) { return s !== key; });
      } else ref = box(items);
      movers.forEach(function (s) {
        if (edge === "left") s.left = ref.left;
        if (edge === "centre") s.left = ref.left + (ref.width - s.width) / 2;
        if (edge === "right") s.left = ref.left + ref.width - s.width;
        if (edge === "top") s.top = ref.top;
        if (edge === "middle") s.top = ref.top + (ref.height - s.height) / 2;
        if (edge === "bottom") s.top = ref.top + ref.height - s.height;
      });
      return context.sync().then(function () { ST.toast("Aligned " + ST.plural(movers.length, "shape") + "." + note); ST.refreshSelection(); });
    });
  }

  // ---------- Distribute ----------
  function distribute(horizontal) {
    var gap = amount("arrGap");
    if (gap === null) { ST.toast("Check the gap. Use a number or a formula like g or 0.5g.", true); return; }
    withBoxes(function (context, items) {
      if (items.length < 2) { ST.toast("Select at least two shapes.", true); return; }
      var pos = horizontal ? "left" : "top", size = horizontal ? "width" : "height";
      items.sort(function (a, b) { return a[pos] - b[pos]; });
      var at = items[0][pos] + items[0][size];
      for (var i = 1; i < items.length; i++) { items[i][pos] = at + gap; at = items[i][pos] + items[i][size]; }
      return context.sync().then(function () { ST.toast("Placed " + ST.plural(items.length, "shape") + " " + (horizontal ? "across" : "down") + " with " + ST.nice(gap / PT) + " in gaps."); ST.refreshSelection(); });
    });
  }
  function spread(horizontal) {
    withBoxes(function (context, items) {
      if (items.length < 3) { ST.toast("Select at least three shapes to spread evenly.", true); return; }
      var pos = horizontal ? "left" : "top", size = horizontal ? "width" : "height";
      items.sort(function (a, b) { return a[pos] - b[pos]; });
      var first = items[0], last = items[items.length - 1];
      var start = first[pos], end = Math.max.apply(null, items.map(function (s) { return s[pos] + s[size]; }));
      var total = items.reduce(function (sum, s) { return sum + s[size]; }, 0);
      var gap = (end - start - total) / (items.length - 1);
      var at = start;
      items.forEach(function (s) { s[pos] = at; at += s[size] + gap; });
      return context.sync().then(function () {
        ST.toast("Spread " + ST.plural(items.length, "shape") + " with " + ST.nice(gap / PT) + " in gaps." + (gap < 0 ? " They overlap, the shapes don't fit." : ""));
        ST.refreshSelection();
      });
    });
  }

  // ---------- Tidy ----------
  // The largest shape this one sits on, such as the card under a label, if any. A little may
  // stick out, and a text box may be exactly the size of its card. A picture on a picture is only a pile of photos, so those are told apart.
  function under(s, items) {
    var area = function (b) { return b.width * b.height; };
    var on = function (o, side, size) { return Math.min(s[side] + s[size], o[side] + o[size]) - Math.max(s[side], o[side]) >= 0.9 * s[size]; };
    return items.filter(function (o) {
      return o.type !== "Line" && (area(o) > area(s) || (area(o) === area(s) && s.type === "TextBox" && o.type !== "TextBox")) && !(s.type === "Image" && o.type === "Image") && on(o, "left", "width") && on(o, "top", "height");
    }).sort(function (a, b) { return area(b) - area(a); })[0];
  }
  function tidy() {
    var gap = amount("arrGap");
    if (gap === null) { ST.toast("Check the gap. Use a number or a formula like g or 0.5g.", true); return; }
    withBoxes(function (context, items) {
      if (items.length < 2) { ST.toast("Select at least two shapes.", true); return; }
      var hosts = items.map(function (s) {
        var h = under(s, items), up = h;
        while (up) { h = up; up = under(h, items); } // a label on a card on a panel goes with the panel
        return h;
      });
      // A line on its own, such as a timeline's, stays where it is. A slanted one has a type but no zero side.
      var stays = function (s, i) { return !hosts[i] && (s.type === "Line" || isLine(s)); };
      var movers = items.filter(function (s, i) { return !hosts[i] && !stays(s, i); });
      var still = items.filter(stays), riders = items.length - movers.length - still.length;
      if (movers.length < 2) { ST.toast(riders ? "Everything selected sits on one shape. Leave that shape out and retry." : "Select at least two shapes that aren't lines.", true); return; }
      var plan = ST.tidy(movers, gap), off = 0, page = null;
      if (!plan) { ST.toast("Can't tell the rows from the columns. Tidy a few shapes at a time, or group the ones that belong together.", true); return; }
      var moves = items.map(function (s, i) {
        var m = hosts[i] || s, to = plan.at[movers.indexOf(m)];
        return to && { left: s.left + to.left - m.left, top: s.top + to.top - m.top, width: s.width, height: s.height };
      });
      // Flat lines that will run through a shape they were clear of, such as dividers
      var over = function (l, b) { return Math.min(l.left + l.width, b.left + b.width - 0.5) >= Math.max(l.left, b.left + 0.5) && Math.min(l.top + l.height, b.top + b.height - 0.5) >= Math.max(l.top, b.top + 0.5); };
      var crossed = still.filter(function (l) { return isLine(l) && items.some(function (s, i) { return moves[i] && over(l, moves[i]) && !over(l, s); }); }).length;
      items.forEach(function (s, i) { if (moves[i]) { s.left = moves[i].left; s.top = moves[i].top; } });
      if (ST.supports("1.10")) { page = context.presentation.pageSetup; page.load("slideWidth,slideHeight"); }
      return context.sync().then(function () {
        if (page) off = moves.filter(function (m) { return m && (m.left < -0.5 || m.top < -0.5 || m.left + m.width > page.slideWidth + 0.5 || m.top + m.height > page.slideHeight + 0.5); }).length;
        var into = [plan.rows && ST.plural(plan.rows, "row"), plan.cols && ST.plural(plan.cols, "column")].filter(Boolean);
        ST.toast("Tidied " + ST.plural(movers.length, "shape") + " into " + ST.joinWords(into) + " with " + ST.nice(gap / PT) + " in gaps." +
          (riders ? " " + ST.plural(riders, "shape") + " moved with the shape under " + (riders === 1 ? "it" : "them") + "." : "") +
          (still.length ? " " + ST.plural(still.length, "line") + " stayed" + (crossed ? ", and " + crossed + " now " + (crossed === 1 ? "crosses" : "cross") + " a shape" : "") + "." : "") +
          (off ? " " + ST.plural(off, "shape") + (off === 1 ? " runs" : " run") + " off the slide." : ""));
        ST.refreshSelection();
      });
    });
  }

  // ---------- Move ----------
  function nudge(dx, dy) {
    var d = amount("arrNudge");
    if (d === null) { ST.toast("Check the nudge amount.", true); return; }
    ST.withSelection(["left", "top"], function (context, items) {
      items.forEach(function (s) { s.left += dx * d; s.top += dy * d; });
      return context.sync().then(function () { ST.refreshSelection(); });
    });
  }
  // Changes width and height by the nudge amount, keeping Size's reference point still
  function resizeBy(dw, dh) {
    var d = amount("arrNudge");
    if (d === null) { ST.toast("Check the nudge amount.", true); return; }
    var a = ST.state.anchor || 0, fx = (a % 3) / 2, fy = Math.floor(a / 3) / 2;
    ST.withSelection(["left", "top", "width", "height"], function (context, items) {
      var skipped = 0;
      items.forEach(function (s) {
        var w = s.width + dw * d, h = s.height + dh * d;
        // A line keeps its zero side, and nothing shrinks to nothing
        if ((dw && s.width > 0 && w < 1) || (dh && s.height > 0 && h < 1)) { skipped++; return; }
        if (dw && s.width > 0) { s.left -= (w - s.width) * fx; s.width = w; }
        if (dh && s.height > 0) { s.top -= (h - s.height) * fy; s.height = h; }
      });
      return context.sync().then(function () {
        if (skipped) ST.toast(ST.plural(skipped, "shape") + " can't get any smaller.", true);
        ST.refreshSelection();
      });
    });
  }
  function swap() {
    withBoxes(function (context, items) {
      if (items.length !== 2) { ST.toast("Select exactly two shapes to swap.", true); return; }
      var a = items[0], b = items[1], l = a.left, t = a.top;
      a.left = b.left; a.top = b.top; b.left = l; b.top = t;
      return context.sync().then(function () { ST.toast("Swapped the two shapes."); ST.refreshSelection(); });
    });
  }

  // ---------- Copy and paste position and size ----------
  function inches(pt) { return ST.nice(Math.round(pt / PT * 100) / 100); }
  function showCopied() {
    $("posPaste").disabled = !copied;
    // The size reads as in the ruler, by the shape's own sides
    $("posCopied").textContent = copied
      ? "Copied: left " + inches(copied.left) + ", top " + inches(copied.top) + " in. " + inches(copied.turned ? copied.height : copied.width) + " x " + inches(copied.turned ? copied.width : copied.height) + " in."
      : "Nothing copied yet";
  }
  function copy() {
    withBoxes(function (context, items) {
      var s = items[0];
      copied = { left: s.left, top: s.top, width: s.width, height: s.height, turned: !!s.turned };
      showCopied();
      ST.toast(items.length > 1 ? "Copied the first selected shape." : "Copied position and size.");
    }, "Select the shape to copy first.");
  }
  // Works out where a shape goes. The chosen anchor point of the shape lands on the same
  // point of the copied box (Position), or stays where it is (Size only). flip: the sides trade
  // places, see turnsDiffer.
  function placement(s, box, what, anchor, flip) {
    var fx = (anchor % 3) / 2, fy = Math.floor(anchor / 3) / 2;
    var size = what !== "position", pos = what !== "size";
    var w = size ? (flip ? box.height : box.width) : s.width, h = size ? (flip ? box.width : box.height) : s.height;
    var ax = pos ? box.left + box.width * fx : s.left + s.width * fx;
    var ay = pos ? box.top + box.height * fy : s.top + s.height * fy;
    return { left: ax - w * fx, top: ay - h * fy, width: w, height: h };
  }
  // A copied size goes along the shape's own sides: along the text of a turned label, and along
  // a line in the direction it already has, as in Size
  function turnsDiffer(s) {
    if (isLine(s) && isLine(copied)) return !s.width !== !copied.width;
    return !!s.turned !== copied.turned;
  }
  function isLine(b) { return !b.width || !b.height; }
  function paste() {
    if (!copied) { ST.toast("Copy a shape first.", true); return; }
    withBoxes(function (context, items) {
      var what = ST.state.pasteWhat || "both", anchor = ST.state.pasteAnchor || 0;
      items.forEach(function (s) {
        var p = placement(s, copied, what, anchor, turnsDiffer(s));
        if (what !== "position") {
          s.width = p.width; s.height = p.height;
          // A turned box makes every side at least 1 pt, so a line's zero side goes to the shape itself
          if (s.turned && !s.inset) { if (!p.width) s.shape.height = 0; if (!p.height) s.shape.width = 0; }
        }
        s.left = p.left; s.top = p.top;
      });
      return context.sync().then(function () {
        var word = what === "both" ? "position and size" : what;
        ST.toast("Pasted " + word + " onto " + ST.plural(items.length, "shape") + ".");
        ST.refreshSelection();
      });
    }, "Select the shapes to paste onto.");
  }

  function renderPaste() {
    var seg = $("pasteWhat");
    if (!seg.children.length) ST.ui.seg(seg, [["position", "Position"], ["size", "Size"], ["both", "Both"]], function (v) { ST.state.pasteWhat = v; ST.changed(); });
    ST.ui.mark(seg, ST.state.pasteWhat || "both");
    var el = $("pasteAnchor");
    if (!el.children.length) {
      ANCHOR_NAMES.forEach(function (name, i) {
        var b = document.createElement("button");
        b.title = "Line up the " + name + " corner";
        if (i === 1 || i === 3 || i === 5 || i === 7) b.title = "Line up the " + name + " edge";
        if (i === 4) b.title = "Line up the centre";
        b.setAttribute("aria-label", b.title);
        b.addEventListener("click", function () { ST.state.pasteAnchor = i; ST.changed(); });
        el.appendChild(b);
      });
    }
    var a = ST.state.pasteAnchor || 0;
    Array.prototype.forEach.call(el.children, function (b, i) { b.classList.toggle("on", i === a); });
    $("pasteAnchorName").textContent = ANCHOR_NAMES[a];
  }
  // ---------- Build ----------
  function seg(id, options, key) {
    ST.ui.seg($(id), options, function (v) { ST.state[key] = v; ST.save(); renderSegs(); });
  }
  function renderSegs() {
    ST.ui.mark($("arrAlignTo"), ST.state.arrAlignTo);
  }
  function updateCalc() {
    var el = $("arrGapCalc");
    if (!el) return;
    var v = amount("arrGap");
    var typed = String(ST.state.arrGap || "").trim(), gFirst = !!ST.lengthOpts();
    ST.readout(el, typed ? (v === null ? "Gap: check the formula" : "Gap = " + (gFirst ? ST.gText(v / PT) : ST.exact(v / PT) + " in")) : "");
    el.title = typed && v !== null && gFirst ? ST.exact(v / PT) + " in" : "";
    el.className = v === null ? "calc bad" : "calc";
  }

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    var row = $("arrAlign");
    ALIGN.forEach(function (a) {
      var b = document.createElement("button");
      b.className = "tool-btn"; b.title = a[1]; b.setAttribute("aria-label", a[1]); b.innerHTML = a[2];
      b.addEventListener("click", function () { ST.setRepeat(a[1], function () { align(a[0]); }); align(a[0]); });
      row.appendChild(b);
    });
    seg("arrAlignTo", [["selection", "Selection"], ["area", "Grid area"], ["key", "Largest"]], "arrAlignTo");
    ST.bindField($("arrGap"), "arrGap");
    ST.bindField($("arrNudge"), "arrNudge");
    $("arrDistH").addEventListener("click", function () { ST.setRepeat("Distribute across", function () { distribute(true); }); distribute(true); });
    $("arrDistV").addEventListener("click", function () { ST.setRepeat("Distribute down", function () { distribute(false); }); distribute(false); });
    $("arrTidy").addEventListener("click", function () { ST.setRepeat("Tidy", tidy); tidy(); });
    $("arrGap").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); distribute(true); } });
    $("arrSpreadH").addEventListener("click", function () { ST.setRepeat("Even gaps across", function () { spread(true); }); spread(true); });
    $("arrSpreadV").addEventListener("click", function () { ST.setRepeat("Even gaps down", function () { spread(false); }); spread(false); });
    $("arrSwap").addEventListener("click", swap);
    Array.prototype.forEach.call(body.querySelectorAll("[data-nudge]"), function (b) {
      var d = b.getAttribute("data-nudge").split(",").map(Number);
      b.addEventListener("click", function () { nudge(d[0], d[1]); });
    });
    renderSegs();
    $("posCopy").addEventListener("click", copy);
    $("posPaste").addEventListener("click", paste);
    ST.on("change", renderPaste, "arrange");
    ST.on("reset", renderPaste);
    renderPaste(); showCopied();
    ST.on("change", updateCalc, "arrange");
    ST.on("reset", renderSegs);
  }

  // Used by keyboard shortcuts (js/shortcuts.js) and Select similar
  ST.position = {
    nudge: nudge,
    resizeBy: resizeBy,
    placement: placement
  };

  ST.registerTool({
    id: "arrange",
    title: "Position",
    icon: ICON,
    levels: [1, 2, 3],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Lines up, spaces, nudges and copies the position of shapes.", steps: ["Select shapes.", "Click an align button, Across, Down or Tidy.", "Or copy one shape's position and paste it onto others."] },
    build: build
  });
})();
