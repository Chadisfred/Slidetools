/* Grid tool (id "layout"): grid size, presets, preview, position, Draw and Fit, and a grid saved in
   the presentation that colleagues are offered. */
(function () {
  "use strict";

  var ST = window.ST, PT = ST.PT, $ = ST.$;

  ST.PRESETS = [
    { id: "full", name: "Full", cols: 1 },
    { id: "split", name: "Split", cols: 2 },
    { id: "thirds", name: "Thirds", cols: 3 },
    { id: "quarters", name: "Quarters", cols: 4 },
    { id: "golden", name: "Golden", cols: 2, weights: [7.73, 4.77] },
    { id: "sidebar", name: "Sidebar", cols: 2, weights: [3, 9.5] },
    { id: "custom", name: "Custom", cols: 0 },
    { id: "960", name: "960", cols: 12 }
  ];
  var GRID_KEYS = ["spacing", "maxW", "maxH", "cols", "rows", "hIdx", "vIdx", "colRatio", "rowRatio"];

  var defaults = {
    spacing: "0.42", maxW: "12.5", maxH: "5", cols: "5", rows: "1",
    left: "0.42", top: "1.25", hIdx: 2, vIdx: 2, preset: "custom", colRatio: "", rowRatio: "",
    drawRounded: false, groupDrawn: false, drawNoOutline: true
  };
  ST.addDefaults(defaults);
  // Saved presets are kept out of the tool defaults so Reset doesn't delete them.
  ST.addDefaults({ customPresets: [] });
  // Neither does it forget your grid from before you used a deck's (gridMine), or the deck grids you
  // turned down (gridKept, by the time each was saved).
  ST.addDefaults({ gridMine: null, gridKept: [] });

  // Lucide icon "columns-3" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="18" height="18" x="3" y="3" rx="2" /><path d="M9 3v18" /><path d="M15 3v18" /></svg>';

  var MARKUP =
    '<div class="chips" id="chips"></div>' +
    '<div class="stage" id="stage" data-min="2"></div>' +
    '<div class="result" id="result" data-min="2"></div>' +
    '<div class="tiles" data-min="3">' +
      '<div class="tile"><span>Across</span><b id="tGapH"></b></div>' +
      '<div class="tile"><span>Down</span><b id="tGapV"></b></div>' +
      '<div class="tile"><span>Grid</span><b id="tGrid"></b></div>' +
      '<div class="tile"><span>Cells</span><b id="tTotal"></b></div>' +
    '</div>' +
    '<div class="row">' +
      '<label class="field">Columns<div class="stepper"><input type="text" id="cols" inputmode="numeric"><button data-step="cols:-1" title="Fewer columns">&minus;</button><button data-step="cols:1" title="More columns">+</button></div></label>' +
      '<label class="field">Rows<div class="stepper"><input type="text" id="rows" inputmode="numeric"><button data-step="rows:-1" title="Fewer rows">&minus;</button><button data-step="rows:1" title="More rows">+</button></div></label>' +
    '</div>' +
    '<label class="field" data-min="2"><span class="label-row">Grid spacing (g)' + ST.info("The basic step for the whole panel. Gaps, snapping and table sizes are measured in g. Type 30pt to match a 30 pt guide grid.", "About grid spacing") + '</span><input type="text" id="spacing" inputmode="decimal"></label>' +
    '<div class="row" data-min="2">' +
      '<label class="field">Area width<input type="text" id="maxW" inputmode="decimal"></label>' +
      '<label class="field">Area height<input type="text" id="maxH" inputmode="decimal"></label>' +
    '</div>' +
    '<div class="row" data-min="3">' +
      '<label class="field">Left<input type="text" id="left" inputmode="decimal"></label>' +
      '<label class="field">Top<input type="text" id="top" inputmode="decimal"></label>' +
    '</div>' +
    '<button class="btn small" id="useArea" data-min="2" title="Set the grid area from the selected shapes">Use selection as area</button>' +
    '<div class="sublabel label-row" data-min="2">Gap between columns' + ST.info("A fraction of g. 1/2 means the gap is half the grid spacing. None puts cells edge to edge.", "About the gap") + '</div>' +
    '<div class="seg" id="segH" data-min="2"></div>' +
    '<div class="sublabel" data-min="2">Gap between rows</div>' +
    '<div class="seg" id="segV" data-min="2"></div>' +
    '<div class="row" data-min="2">' +
      '<label class="field"><span class="label-row">Column ratio' + ST.info("Leave empty for equal columns. Each number is a share of the width left after the gaps, so 2:1:1 makes the first column twice as wide as the others. The number of parts sets the number of columns.", "About ratios") + '</span><input type="text" id="colRatio" placeholder="e.g. 2:1:1"></label>' +
      '<label class="field">Row ratio<input type="text" id="rowRatio" placeholder="e.g. 1:3"></label>' +
    '</div>' +
    '<div class="sublabel label-row" data-min="2">Grid in this deck' + ST.info("Save your grid in the presentation, so everyone who opens it is offered the same one. Nobody's grid changes until they accept.", "About the grid in this deck") + '</div>' +
    '<div class="calc" id="gridNote" data-min="2"></div>' +
    '<div class="btn-row" data-min="2">' +
      '<button class="btn small" id="gridSave" title="Save this grid in the presentation">Save in deck</button>' +
      '<button class="btn small" id="gridUse" title="Change your grid to the deck\'s">Use deck grid</button>' +
    '</div>' +
    '<button class="btn small" id="gridBack" title="Return to your grid from before" hidden>Back to my grid</button>' +
    '<div class="toggle" data-min="3">Draw with rounded corners<label class="switch"><input type="checkbox" id="drawRounded"><span></span></label></div>' +
    '<div class="toggle" data-min="3">Draw without outlines<label class="switch"><input type="checkbox" id="drawNoOutline"><span></span></label></div>' +
    '<div class="toggle" data-min="3">Group shapes after drawing<label class="switch"><input type="checkbox" id="groupDrawn"><span></span></label></div>' +
    '<div class="inline" data-min="3">' +
      '<label class="field">Save this grid as a preset<input type="text" id="presetName" placeholder="Preset name" maxlength="24"></label>' +
      '<button class="btn small" id="savePreset">Save</button>' +
    '</div>' +
    '<div class="btn-row">' +
      '<button class="btn primary" id="draw">Draw on slide</button>' +
      '<button class="btn" id="fit">Fit selection</button>' +
    '</div>';

  // ---------- Rendering ----------
  function render() {
    var grid = ST.grid, res = $("result");
    if (!grid.valid) {
      res.textContent = "Spacing is too large for this area";
      res.className = "result bad";
    } else if (grid.weighted || grid.tall) {
      res.textContent = (grid.weighted ? grid.widths.map(function (w) { return w.toFixed(2); }).join(" + ") : grid.widths[0].toFixed(2)) + " x " +
        (grid.tall ? grid.heights.map(function (h) { return h.toFixed(2); }).join(" / ") : grid.cellH.toFixed(2)) + " in";
      res.className = res.textContent.length > 24 ? "result long" : "result";
    } else {
      res.textContent = grid.widths[0].toFixed(3) + " x " + grid.cellH.toFixed(3) + " in";
      res.className = "result";
    }
    $("tGapH").textContent = grid.gapH.toFixed(2) + '"';
    $("tGapV").textContent = grid.gapV.toFixed(2) + '"';
    $("tGrid").textContent = grid.cols + " x " + grid.rows;
    $("tTotal").textContent = grid.cols * grid.rows;
    $("draw").disabled = !grid.valid;
    $("fit").disabled = !grid.valid;
    renderSeg("segH", ST.state.hIdx);
    renderSeg("segV", ST.state.vIdx);
    renderChips();
    drawStage();
  }

  function drawStage() {
    var stage = $("stage"), grid = ST.grid;
    if (!stage.clientWidth) return; // hidden at this detail level
    var W = stage.clientWidth, H = stage.clientHeight, pad = 10;
    var cells = stage.querySelectorAll(".cell"), needed = grid.cols * grid.rows;
    for (var n = cells.length; n < needed; n++) {
      var d = document.createElement("div");
      d.className = "cell";
      stage.insertBefore(d, stage.querySelector(".sel-outline"));
    }
    for (n = cells.length - 1; n >= needed; n--) stage.removeChild(cells[n]);
    cells = stage.querySelectorAll(".cell");
    if (!grid.valid) {
      Array.prototype.forEach.call(cells, function (c) { c.style.opacity = 0; });
      drawOutlines(stage, null);
      return;
    }
    var scale = Math.min((W - 2 * pad) / grid.maxW, (H - 2 * pad) / grid.maxH);
    var ox = (W - grid.maxW * scale) / 2, oy = (H - grid.maxH * scale) / 2;
    // The grid area, drawn as a slide with a dashed guide just outside it
    var area = stage.querySelector(".area");
    if (!area) { area = document.createElement("div"); area.className = "area"; stage.insertBefore(area, stage.firstChild); }
    area.style.left = (ox - 4) + "px"; area.style.top = (oy - 4) + "px";
    area.style.width = (grid.maxW * scale + 8) + "px"; area.style.height = (grid.maxH * scale + 8) + "px";
    var i = 0, y = oy;
    for (var r = 0; r < grid.rows; r++) {
      var x = ox;
      for (var c = 0; c < grid.cols; c++) {
        var el = cells[i++];
        el.style.opacity = 1;
        el.style.left = x + "px";
        el.style.top = y + "px";
        el.style.width = Math.max(1, grid.widths[c] * scale) + "px";
        el.style.height = Math.max(1, grid.heights[r] * scale) + "px";
        x += (grid.widths[c] + grid.gapH) * scale;
      }
      y += (grid.heights[r] + grid.gapV) * scale;
    }
    drawOutlines(stage, { scale: scale, ox: ox, oy: oy });
  }

  // Dashed outlines show where the selected shapes sit compared with the grid area.
  function drawOutlines(stage, frame) {
    var items = frame && ST.selection.count <= 40 ? ST.selection.items : [];
    var outlines = stage.querySelectorAll(".sel-outline");
    for (var n = outlines.length; n < items.length; n++) {
      stage.appendChild(Object.assign(document.createElement("div"), { className: "sel-outline" }));
    }
    for (n = outlines.length - 1; n >= items.length; n--) stage.removeChild(outlines[n]);
    outlines = stage.querySelectorAll(".sel-outline");
    items.forEach(function (s, i) {
      var o = outlines[i];
      o.style.left = (frame.ox + (s.left - ST.grid.left) * frame.scale) + "px";
      o.style.top = (frame.oy + (s.top - ST.grid.top) * frame.scale) + "px";
      o.style.width = Math.max(2, s.w * frame.scale) + "px";
      o.style.height = Math.max(2, s.h * frame.scale) + "px";
    });
  }

  function renderSeg(id, selected) {
    var el = $(id);
    if (!el.children.length) {
      ST.FRACTION_ORDER.forEach(function (i) {
        var b = document.createElement("button");
        b.textContent = ST.FRACTION_LABELS[i];
        b.setAttribute("data-i", i);
        b.addEventListener("click", function () {
          if (id === "segH") ST.state.hIdx = i; else ST.state.vIdx = i;
          markCustom("hIdx");
          ST.changed();
        });
        el.appendChild(b);
      });
    }
    Array.prototype.forEach.call(el.children, function (b) { b.classList.toggle("on", +b.getAttribute("data-i") === selected); });
  }

  function chipIcon(p) {
    var parts = p.weights ? p.weights : null, gap = 1.5, svg = "", x = 1, widths = [];
    var n = p.cols || 3;
    if (parts) { var t = parts[0] + parts[1]; widths = parts.map(function (w) { return (26 - gap) * w / t; }); }
    else if (p.id === "custom") { widths = [5, 9, 5, 4]; }
    else { n = Math.min(n, 12); for (var i = 0; i < n; i++) widths.push((26 - gap * (n - 1)) / n); }
    var rows = p.user ? Math.min(3, Math.max(1, Math.floor(ST.num(p.rows)) || 1)) : 1;
    var rh = (12 - (rows - 1) * 1.5) / rows;
    for (var r = 0; r < rows; r++) {
      x = 1;
      widths.forEach(function (w) {
        svg += '<rect x="' + x.toFixed(2) + '" y="' + (1 + r * (rh + 1.5)).toFixed(2) + '" width="' + w.toFixed(2) + '" height="' + rh.toFixed(2) + '" rx="1.2" fill="currentColor" opacity="0.85"/>';
        x += w + gap;
      });
    }
    return '<svg viewBox="0 0 28 14">' + svg + "</svg>";
  }

  var chipSignature = "";
  function renderChips() {
    var el = $("chips");
    var all = ST.PRESETS.concat(ST.state.customPresets || []);
    var sig = all.map(function (p) { return p.id; }).join("|");
    if (sig !== chipSignature) {
      chipSignature = sig;
      el.innerHTML = "";
      all.forEach(function (p) {
        var b = document.createElement("button");
        b.className = "chip";
        b.setAttribute("data-id", p.id);
        b.title = p.user ? p.name + " (your preset)" : p.name;
        b.innerHTML = chipIcon(p) + "<span></span>";
        b.querySelector("span").textContent = p.name;
        b.addEventListener("click", function () { applyPreset(p); });
        if (p.user) {
          var del = document.createElement("span");
          del.className = "del";
          del.title = "Delete this preset";
          del.textContent = "×";
          del.addEventListener("click", function (e) { e.stopPropagation(); deletePreset(p.id); });
          b.appendChild(del);
        }
        el.appendChild(b);
      });
    }
    Array.prototype.forEach.call(el.children, function (b) { b.classList.toggle("on", b.getAttribute("data-id") === ST.state.preset); });
  }

  // ---------- Presets ----------
  function applyPreset(p) {
    var s = ST.state;
    s.preset = p.id;
    if (p.user) {
      GRID_KEYS.forEach(function (k) { if (p[k] !== undefined) s[k] = p[k]; });
      ST.emit("reset"); // refresh the boxes
    } else if (p.cols) {
      s.cols = String(p.cols); $("cols").value = s.cols;
      s.colRatio = ""; $("colRatio").value = "";
    }
    ST.changed();
  }
  function markCustom(key) {
    var s = ST.state, p = ST.presetById(s.preset);
    if (!p || p.id === "custom") return;
    if (p.user) { s.preset = "custom"; return; }
    if (key === "cols" && String(p.cols) === String(s.cols)) return;
    if (["spacing", "maxW", "maxH", "cols"].indexOf(key) >= 0) s.preset = "custom";
  }
  function savePreset() {
    var name = $("presetName").value.trim();
    if (!name) { ST.toast("Type a name for the preset first.", true); $("presetName").focus(); return; }
    var p = { id: "u" + Date.now(), name: name, user: true };
    GRID_KEYS.forEach(function (k) { p[k] = ST.state[k]; });
    ST.state.customPresets = (ST.state.customPresets || []).concat([p]);
    ST.state.preset = p.id;
    $("presetName").value = "";
    ST.changed();
    ST.toast("Saved preset “" + name + "”.");
  }
  function deletePreset(id) {
    var p = ST.presetById(id);
    ST.state.customPresets = (ST.state.customPresets || []).filter(function (x) { return x.id !== id; });
    if (ST.state.preset === id) ST.state.preset = "custom";
    ST.changed();
    ST.toast("Deleted preset “" + (p ? p.name : "") + "”.");
  }

  // Share settings: your grid presets, kept on this computer
  ST.shareable({
    id: "presets", label: "Layout presets", order: 6,
    list: function () { return ST.state.customPresets || []; },
    put: function (list) { ST.state.customPresets = list; ST.changed(); ST.emit("reset"); return Promise.resolve(); },
    out: function (p) { return ST.deepCopy(p); },
    make: function (p, id, ctx) { var n = ST.deepCopy(p); n.id = "u" + ctx.stamp + "_" + (ctx.n = (ctx.n || 0) + 1); n.user = true; return n; }, // a count of its own: string ids make the id passed in always 1
    update: ST.shareable.copyFields
  });

  // ---------- The grid saved in the deck ----------
  // One tag holds { spacing, maxW, maxH, left, top, cols, rows, hIdx, vIdx, colRatio, rowRatio, at }.
  // It is only offered: a grid changes when its owner clicks Use deck grid.
  var DECK_KEY = "SLIDETOOLS_GRID", OWN_KEYS = GRID_KEYS.concat(["left", "top", "preset"]);
  var PARTS = [["columns", "cols", "colRatio"], ["rows", "rows", "rowRatio"], ["spacing", "spacing"], ["area", "maxW", "maxH", "left", "top"], ["gaps", "hIdx", "vIdx"]];
  var deckGrid = null, deckRead = false;
  // The current grid as it is saved. Worked out numbers, so 30pt and 0.41667 are the same grid, and
  // Golden and Sidebar as ratios, so it doesn't lean on a preset.
  function gridNow() {
    var g = ST.grid, s = ST.state, p = ST.presetById(s.preset), out = { hIdx: s.hIdx, vIdx: s.vIdx };
    ["spacing", "maxW", "maxH", "left", "top", "cols", "rows"].forEach(function (k) { out[k] = ST.exact(g[k]); });
    out.colRatio = (ST.parseRatio(s.colRatio, ST.MAX_COLS) || []).join(":") || (p && p.weights && g.cols === 2 ? p.weights.join(":") : "");
    out.rowRatio = (ST.parseRatio(s.rowRatio, ST.MAX_ROWS) || []).join(":");
    return out;
  }
  // The names of the parts where the deck's grid and yours differ
  function gridDiff() {
    var now = gridNow();
    return PARTS.filter(function (p) { return p.slice(1).some(function (k) { return now[k] !== deckGrid[k]; }); }).map(function (p) { return p[0]; });
  }
  function readDeckGrid() {
    return ST.tagStore.get(DECK_KEY).then(function (v) {
      deckRead = true;
      deckGrid = v && v.spacing > 0 && v.maxW > 0 && v.maxH > 0 && v.cols > 0 && v.rows > 0 && ST.FRACTIONS[v.hIdx] !== undefined && ST.FRACTIONS[v.vIdx] !== undefined ? v : null;
      renderDeckGrid();
    });
  }
  function renderDeckGrid() {
    var diff = deckGrid ? gridDiff() : [], differs = diff.length > 0;
    var text = deckGrid ? deckGrid.cols + " x " + deckGrid.rows + ", g " + ST.nice(deckGrid.spacing) + " in. " : "";
    var where = "differs from yours in " + ST.joinWords(diff) + ".";
    renderOffer(differs && ST.state.gridKept.indexOf(deckGrid.at) < 0 ? "This deck has its own grid: " + text + "It " + where : "");
    if (!$("gridNote")) return; // the tool isn't built yet
    ST.readout($("gridNote"), deckGrid ? text + (differs ? "It " + where : "Same as yours.") : "None saved");
    $("gridSave").textContent = differs ? "Replace deck grid" : "Save in deck";
    $("gridSave").disabled = !ST.grid.valid || (!!deckGrid && !differs);
    $("gridUse").disabled = !differs;
    $("gridBack").hidden = !ST.state.gridMine;
  }
  // The offer sits above the tools, so it is seen whichever tool is open
  function renderOffer(text) {
    var banner = $("banner"), offer = $("gridOffer");
    if (!text) { if (offer) { offer.remove(); banner.hidden = true; } return; }
    if (!offer) {
      if (!banner.hidden) return; // this PowerPoint is too old, which matters more
      banner.appendChild(ST.html('<div id="gridOffer" role="status"><span></span><div class="btn-row" style="margin-top:8px"><button class="btn small" id="offerUse">Use deck grid</button><button class="btn small" id="offerKeep">Keep mine</button></div></div>'));
      $("offerUse").addEventListener("click", useDeckGrid);
      $("offerKeep").addEventListener("click", function () { keepMine(); ST.changed(); ST.toast("Kept your grid. The deck's stays available in Grid."); });
      banner.hidden = false;
    }
    $("gridOffer").firstChild.textContent = text;
  }
  function keepMine() { if (deckGrid) ST.state.gridKept = ST.state.gridKept.concat([deckGrid.at]).slice(-50); }
  function setGrid(values) {
    OWN_KEYS.forEach(function (k) { ST.state[k] = values[k]; });
    ST.emit("reset"); // refresh the boxes
    ST.changed();
  }
  function useDeckGrid() {
    if (!ST.state.gridMine) {
      ST.state.gridMine = {};
      OWN_KEYS.forEach(function (k) { ST.state.gridMine[k] = ST.state[k]; });
    }
    setGrid(Object.assign({}, deckGrid, { preset: "custom" }));
    ST.toast("Using the deck's grid. Back to my grid, in Grid, returns yours.");
  }
  function backToMine() {
    var mine = ST.state.gridMine;
    ST.state.gridMine = null;
    keepMine();
    setGrid(mine);
    ST.toast("Back to your own grid.");
  }
  function saveInDeck() {
    if (!ST.needOffice() || !ST.require("1.3", "save the grid in the presentation")) return;
    var v = gridNow(), first = !deckRead;
    v.at = Date.now();
    // shortcut: a grid a colleague saved since this panel opened is replaced unseen, read the tag again first if that happens
    (first ? readDeckGrid() : Promise.resolve()).then(function () {
      if (first && deckGrid) { ST.toast("This deck already has a grid. Check it before you replace it.", true); return; }
      return ST.tagStore.save(DECK_KEY, v).then(function () {
        deckGrid = v;
        ST.state.gridMine = null; // this grid is yours now
        ST.changed();
        ST.toast("Saved the grid in this deck. Colleagues are offered it when they open the panel.");
      });
    }).catch(function (e) { ST.toast(ST.failText("save the grid in this deck", e), true); });
  }
  ST.on("change", renderDeckGrid);
  ST.on("ready", function () { if (ST.supports("1.3")) readDeckGrid().catch(function () { /* read again when saving */ }); });

  // ---------- Slide actions ----------
  function useArea() {
    if (!ST.needOffice()) return;
    var items = ST.selection.items;
    if (!items.length) { ST.toast("Select a shape or placeholder to use as the grid area.", true); return; }
    var l = Infinity, t = Infinity, r = -Infinity, b = -Infinity;
    items.forEach(function (s) {
      l = Math.min(l, s.left); t = Math.min(t, s.top);
      r = Math.max(r, s.left + s.w); b = Math.max(b, s.top + s.h);
    });
    var s = ST.state;
    s.left = ST.exact(l); s.top = ST.exact(t); s.maxW = ST.exact(r - l); s.maxH = ST.exact(b - t);
    markCustom("maxW");
    ST.emit("reset");
    ST.changed();
    ST.toast("Grid area set to " + s.maxW + " x " + s.maxH + " in.");
  }

  function drawGrid() {
    if (!ST.needOffice()) return;
    var grid = ST.calculate();
    if (!grid.valid) { ST.toast("The grid doesn't fit its area. Check the spacing, size and number of columns and rows.", true); return; }
    var rounded = ST.state.drawRounded, group = ST.state.groupDrawn, bare = ST.state.drawNoOutline;
    ST.run(function (context) {
      var slides = context.presentation.getSelectedSlides();
      slides.load("items/id");
      return context.sync().then(function () {
        if (!slides.items.length) { ST.toast("Select a slide first.", true); return; }
        var slide = slides.items[0], made = [];
        var y = grid.top;
        for (var r = 0; r < grid.rows; r++) {
          var x = grid.left;
          for (var c = 0; c < grid.cols; c++) {
            var shape = slide.shapes.addGeometricShape(
              rounded ? PowerPoint.GeometricShapeType.roundRectangle : PowerPoint.GeometricShapeType.rectangle,
              { left: x * PT, top: y * PT, width: grid.widths[c] * PT, height: grid.heights[r] * PT });
            shape.name = "Grid R" + (r + 1) + " C" + (c + 1);
            // An outline would show half its weight outside the cell
            if (bare) shape.lineFormat.visible = false;
            shape.load("id");
            made.push({ shape: shape, w: grid.widths[c] * PT, h: grid.heights[r] * PT });
            x += grid.widths[c] + grid.gapH;
          }
          y += grid.heights[r] + grid.gapV;
        }
        return context.sync().then(function () {
          if (rounded && ST.cornersSupported()) {
            made.forEach(function (m) { m.shape.adjustments.set(0, ST.cornerValue(m.w, m.h)); });
            return context.sync();
          }
        }).then(function () {
          return finishDraw(context, slide, made.map(function (m) { return m.shape.id; }), group && made.length > 1);
        }).then(function (note) {
          ST.toast("Drew " + ST.plural(made.length, "shape") + "." + (note || ""));
        });
      });
    });
  }

  // Groups and selects the new shapes where this PowerPoint version allows it.
  function finishDraw(context, slide, ids, group) {
    var note = "";
    var step = Promise.resolve(ids);
    if (group) {
      if (ST.supports("1.8")) {
        step = step.then(function () {
          var g = slide.shapes.addGroup(ids);
          g.load("id");
          g.name = "Grid";
          return context.sync().then(function () { return [g.id]; });
        }).catch(function () { note = " Grouping isn't available here."; return ids; });
      } else {
        note = " " + ST.unsupportedText("group from the panel");
      }
    }
    return step.then(function (selectIds) {
      if (!ST.supports("1.5")) return note;
      slide.setSelectedShapes(selectIds);
      return context.sync().then(function () { return note; }, function () { return note; });
    });
  }

  function fitSelection() {
    var grid = ST.calculate();
    if (!grid.valid) { ST.toast("The grid doesn't fit its area. Check the spacing, size and number of columns and rows.", true); return; }
    var cells = grid.cols * grid.rows;
    ST.withSelection(ST.edges.props(["id", "name", "type", "left", "top", "width", "height"]), function (context, all) {
      if (all.length > cells) { ST.toast(all.length + " shapes are selected, but the grid has " + cells + " cells.", true); return; }
      return ST.crop.place(context, all, function (items) { fitInto(items, grid); }, "Fitted", "");
    });
  }
  function fitInto(items, grid) {
    // Read order: top to bottom, then left to right within each row
    items.sort(function (a, b) { return a.top - b.top; });
    var ordered = [];
    for (var i = 0; i < items.length; i += grid.cols) {
      ordered = ordered.concat(items.slice(i, i + grid.cols).sort(function (a, b) { return a.left - b.left; }));
    }
    ordered.forEach(function (s, i) {
      var r = Math.floor(i / grid.cols), c = i % grid.cols;
      var x = grid.left;
      for (var k = 0; k < c; k++) x += grid.widths[k] + grid.gapH;
      s.left = x * PT;
      var yy = grid.top; for (var q = 0; q < r; q++) yy += grid.heights[q] + grid.gapV;
      s.top = yy * PT;
      s.width = grid.widths[c] * PT;
      s.height = grid.heights[r] * PT;
    });
  }

  // ---------- Build ----------
  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ["spacing", "maxW", "maxH", "cols", "rows", "left", "top"].forEach(function (id) {
      ST.bindField($(id), id, { number: true, onInput: function () { markCustom(id); clearRatio(id); } });
    });
    Array.prototype.forEach.call(body.querySelectorAll("[data-step]"), function (b) {
      b.addEventListener("click", function (e) {
        e.preventDefault();
        var parts = b.getAttribute("data-step").split(":"), id = parts[0], max = id === "cols" ? ST.MAX_COLS : ST.MAX_ROWS;
        var n = Math.min(max, Math.max(1, (Math.floor(ST.num(ST.state[id])) || 1) + parseInt(parts[1], 10)));
        ST.state[id] = String(n);
        $(id).value = ST.state[id];
        markCustom(id);
        clearRatio(id);
        if (id === "cols" && ST.presetById(ST.state.preset) && !ST.presetById(ST.state.preset).user) ST.state.preset = "custom";
        ST.changed();
      });
    });
    // Ratios: the number of parts sets columns or rows. Changing the count by hand clears the ratio.
    [["colRatio", "cols", ST.MAX_COLS], ["rowRatio", "rows", ST.MAX_ROWS]].forEach(function (r) {
      var box = $(r[0]);
      box.value = ST.state[r[0]] || "";
      box.addEventListener("input", function () {
        ST.state[r[0]] = box.value;
        var parts = ST.parseRatio(box.value, r[2]);
        box.classList.toggle("err", parts === null);
        if (parts && parts.length) { ST.state[r[1]] = String(parts.length); $(r[1]).value = ST.state[r[1]]; }
        if (r[1] === "cols") ST.state.preset = "custom";
        ST.changed();
      });
      ST.on("reset", function () { box.value = ST.state[r[0]] || ""; box.classList.remove("err"); });
    });
    var clearRatio = function (id) {
      var key = id === "cols" ? "colRatio" : id === "rows" ? "rowRatio" : null;
      if (!key || !ST.state[key]) return;
      var parts = ST.parseRatio(ST.state[key], 99);
      if (parts && parts.length === Math.floor(ST.num(ST.state[id]))) return;
      ST.state[key] = ""; $(key).value = "";
    };
    ["drawRounded", "groupDrawn", "drawNoOutline"].forEach(function (id) {
      var box = $(id);
      box.checked = !!ST.state[id];
      box.addEventListener("change", function () { ST.state[id] = box.checked; ST.save(); });
      ST.on("reset", function () { box.checked = !!ST.state[id]; });
    });
    $("presetName").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); savePreset(); } });
    $("savePreset").addEventListener("click", savePreset);
    $("useArea").addEventListener("click", useArea);
    $("gridSave").addEventListener("click", saveInDeck);
    $("gridUse").addEventListener("click", useDeckGrid);
    $("gridBack").addEventListener("click", backToMine);
    $("draw").addEventListener("click", drawGrid);
    $("fit").addEventListener("click", fitSelection);

    ST.on("change", render, "layout");
    ST.on("selection", drawStage, "layout");
    ST.on("layout", drawStage, "layout");
    renderDeckGrid();
    render(); // opened after the panel started, no change is on its way to fill the gap buttons
    var resizeFrame = 0; // one redraw per frame while the panel is being resized
    window.addEventListener("resize", function () { if (!resizeFrame) resizeFrame = requestAnimationFrame(function () { resizeFrame = 0; if (ST.isOpen("layout")) drawStage(); }); });
  }

  ST.registerTool({
    id: "layout",
    title: "Grid",
    icon: ICON,
    levels: [1, 2, 3],
    defaultLevel: 2,
    defaults: defaults,
    tip: { what: "Plans columns and rows, draws them on the slide, and fits shapes into them.", steps: ["Set columns, rows and spacing.", "Check the preview.", "Click Draw on slide, or select shapes and click Fit selection."] },
    build: build
  });
})();
