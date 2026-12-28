/* Colours tool: a palette saved in the presentation, plus the theme colours, applied to
   fill, outline or text in one click. Text recolouring keeps Styles links intact.
   Quick buttons swap fill and outline, remove either, and set the outline weight.
   Theme colours are only read, never changed, because they live on the slide master. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$, NS_A = ST.rebuild.NS_A;
  var STORE_KEY = "SLIDETOOLS_COLOURS";
  var SHAPE_TYPES = ["GeometricShape", "TextBox", "Placeholder", "Callout", "Freeform"];
  // PowerPoint's picker order and names.
  var THEME_SLOTS = ["Light1", "Dark1", "Light2", "Dark2", "Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6"];
  var THEME_NAMES = { Light1: "Background 1", Dark1: "Text 1", Light2: "Background 2", Dark2: "Text 2", Accent1: "Accent 1", Accent2: "Accent 2", Accent3: "Accent 3", Accent4: "Accent 4", Accent5: "Accent 5", Accent6: "Accent 6" };
  var XML_SLOTS = { Light1: "lt1", Dark1: "dk1", Light2: "lt2", Dark2: "dk2", Accent1: "accent1", Accent2: "accent2", Accent3: "accent3", Accent4: "accent4", Accent5: "accent5", Accent6: "accent6" };

  var defaults = { colTarget: "fill", colTab: "theme" };
  ST.addDefaults(defaults);

  // Lucide icon "palette" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 22a1 1 0 0 1 0-20 10 9 0 0 1 10 9 5 5 0 0 1-5 5h-2.25a1.75 1.75 0 0 0-1.4 2.8l.3.4a1.75 1.75 0 0 1-1.4 2.8z" /><circle cx="13.5" cy="6.5" r=".5" fill="currentColor" /><circle cx="17.5" cy="10.5" r=".5" fill="currentColor" /><circle cx="6.5" cy="12.5" r=".5" fill="currentColor" /><circle cx="8.5" cy="7.5" r=".5" fill="currentColor" /></svg>';

  var palette = [], theme = [], template = [], loaded = false;

  var norm = ST.color.norm;
  function textOn(hex) { return ST.color.luma(hex) > 150 ? "#1d1d1f" : "#ffffff"; }

  // ---------- Tints and shades, the way Office works them out ----------
  var rgbToHsl = ST.color.toHsl, hslToHex = ST.color.fromHsl;
  // Five variants per theme colour, matching the rows under PowerPoint's theme colours.
  function variants(c) {
    var hsl = rgbToHsl(c.hex), l = hsl[2], steps;
    if (l >= 0.999) steps = [-5, -15, -25, -35, -50];
    else if (l <= 0.001) steps = [50, 35, 25, 15, 5];
    else if (l < 0.2) steps = [90, 75, 50, 25, 10];
    else if (l > 0.8) steps = [-10, -25, -50, -75, -90];
    else steps = [80, 60, 40, -25, -50];
    return steps.map(function (st) {
      var p = st / 100, nl = p > 0 ? l * (1 - p) + p : l * (1 + p);
      return { hex: hslToHex(hsl[0], hsl[1], Math.min(1, Math.max(0, nl))), name: c.name + ", " + (p > 0 ? "Lighter " : "Darker ") + Math.abs(st) + "%", theme: true };
    });
  }
  ST.colourVariants = variants; // exposed for testing

  // ---------- Template colours from the theme file ----------
  // Reads the theme's colour scheme and Custom Colors list.
  var colourOf = function (el) { return ST.theme.colourIn(el); };
  function parseTheme(xml) {
    var doc = new DOMParser().parseFromString(xml, "application/xml"), out = { scheme: [], custom: [] };
    var hexes = ST.theme.scheme(xml);
    THEME_SLOTS.forEach(function (slot) {
      var hex = hexes[XML_SLOTS[slot]];
      if (hex) out.scheme.push({ hex: hex, name: THEME_NAMES[slot], theme: true });
    });
    Array.prototype.forEach.call(doc.getElementsByTagNameNS(NS_A, "custClr"), function (el, i) {
      var hex = colourOf(el);
      if (hex) out.custom.push({ hex: hex, name: el.getAttribute("name") || "Custom colour " + (i + 1), template: true });
    });
    return out;
  }
  // The template's colours come from the theme, which is read once per master and shared
  // with Elements and Typography (ST.theme in js/rebuild.js).
  function readTemplate(context) {
    if (!ST.supports("1.8") || typeof DecompressionStream !== "function" || !ST.theme) return Promise.resolve(null);
    return ST.theme.get(context).then(function (files) {
      var themes = files.map(function (f) { return parseTheme(f.text); });
      return themes.filter(function (t) { return t.custom.length; })[0] || themes.filter(function (t) { return t.scheme.length; })[0] || null;
    }).catch(function () { return null; });
  }

  // Shared with the style editors: their colour pickers suggest these colours.
  function allColours() {
    var tints = [];
    theme.forEach(function (c) { tints = tints.concat(variants(c)); });
    return theme.concat(tints, template, palette);
  }
  // For other tools: every colour, your own list, the template's colours, and reading them
  ST.palette = { list: allColours, mine: function () { return palette; }, template: function () { return template; }, ensure: function () { return ensure(); } };
  function updateDatalist() {
    var dl = document.getElementById("paletteList");
    if (!dl) { dl = document.createElement("datalist"); dl.id = "paletteList"; document.body.appendChild(dl); }
    var seen = {};
    dl.innerHTML = ST.palette.list().filter(function (c) { if (seen[c.hex]) return false; seen[c.hex] = 1; return true; })
      .map(function (c) { return '<option value="' + c.hex.toLowerCase() + '"></option>'; }).join("");
  }

  // ---------- Saving and loading ----------
  // Colours from a deck or a settings code go into the page, so anything but a #RRGGBB hex is left out
  function cleaned(list) { return (Array.isArray(list) ? list : []).filter(function (c) { return c && /^#[0-9a-f]{6}$/i.test(c.hex); }); }
  // Read the first time anything needs them: this tool, Elements, or a style editor's colour
  // picker. Text styles come along, since colouring styled text keeps its link.
  var loading = null;
  function ensure() {
    if (loading) return loading;
    if (ST.textStyles) ST.textStyles.ensure();
    if (!ST.inOffice || !ST.supports("1.3")) { loaded = true; render(); loading = Promise.resolve(palette); return loading; }
    var themeStep = PowerPoint.run(function (context) {
      var themeResults = [];
      var step = Promise.resolve();
      if (ST.supports("1.10")) {
        step = step.then(function () {
          var slides = context.presentation.slides;
          slides.load("items/id");
          return context.sync().then(function () {
            if (!slides.items.length) return;
            var scheme = slides.items[0].themeColorScheme;
            THEME_SLOTS.forEach(function (slot) { themeResults.push({ slot: slot, r: scheme.getThemeColor(slot) }); });
            return context.sync();
          }).then(function () {
            theme = themeResults.map(function (t) { var hex = norm(t.r.value); return hex ? { hex: hex, name: THEME_NAMES[t.slot], theme: true } : null; }).filter(Boolean);
          }).catch(function () { theme = []; });
        });
      }
      return step.then(function () {
        return readTemplate(context).then(function (t) {
          template = t ? t.custom : [];
          if (t && t.scheme.length && theme.length < THEME_SLOTS.length) theme = t.scheme;
        });
      });
    }).catch(function () { /* theme colours stay empty */ });
    var listStep = ST.tagStore.get(STORE_KEY).then(function (v) { palette = cleaned(v); }, function () {
      ST.toast("Couldn't read the colours saved in this presentation.", true);
    });
    loading = Promise.all([themeStep, listStep]).then(function () { loaded = true; render(); return palette; });
    return loading;
  }
  function save() {
    render();
    if (!ST.inOffice || !ST.supports("1.3")) return Promise.resolve();
    return ST.tagStore.save(STORE_KEY, palette).catch(function (e) { ST.toast("Couldn't save colours: " + ST.reason(e), true); });
  }

  // ---------- Applying ----------
  // target: fill, line or text
  var TARGET_NAMES = { fill: "Fill", line: "Outline", text: "Text" };
  function applyColour(c, target) {
    if (!ST.needOffice()) return;
    if (!ST.require("1.5", "work with the selection")) return;
    // Styled text keeps its link, so the text styles must be read first
    var ready = target === "text" && ST.textStyles ? ST.textStyles.ensure() : Promise.resolve();
    return ready.then(function () { return ST.run(function (context) {
      if (target === "text") return applyText(context, c);
      var shapes = context.presentation.getSelectedShapes();
      shapes.load("items/type");
      return context.sync().then(function () {
        var list = shapes.items.filter(function (s) { return target === "line" ? s.type !== "Image" && s.type !== "Group" : SHAPE_TYPES.indexOf(s.type) >= 0; });
        if (!list.length) { ST.toast("Select a shape first.", true); return; }
        list.forEach(function (s) {
          if (target === "fill") s.fill.setSolidColor(c.hex);
          else { s.lineFormat.visible = true; s.lineFormat.color = c.hex; }
        });
        return context.sync().then(function () {
          ST.toast((target === "fill" ? "Filled " : "Outlined ") + ST.plural(list.length, "shape") + " with " + (c.name || c.hex) + ".");
        });
      });
    }); });
  }

  // ---------- Fill and outline buttons ----------
  var WEIGHTS = [["0.25", "&frac14; pt", "Outline 0.25 pt"], ["0.5", "&frac12; pt", "Outline 0.5 pt"], ["1", "1 pt", "Outline 1 pt"], ["2", "2 pt", "Outline 2 pt"]];
  // Runs change(shape) on each selected shape that can take it, in one write, then words the toast
  function onSelected(kinds, load, change, done) {
    if (!ST.needOffice()) return;
    if (!ST.require("1.5", "work with the selection")) return;
    ST.run(function (context) {
      var shapes = context.presentation.getSelectedShapes();
      shapes.load("items/type");
      return context.sync().then(function () {
        var list = shapes.items.filter(function (s) { return kinds(s.type); });
        if (!list.length) { ST.toast("Select a shape first.", true); return; }
        if (!load) return list;
        list.forEach(function (s) { load(s); });
        return context.sync().then(function () { return list; });
      }).then(function (list) {
        if (!list) return;
        var n = 0;
        list.forEach(function (s) { if (change(s) !== false) n++; });
        return context.sync().then(function () { done(n, list.length - n); });
      });
    });
  }
  function fillable(t) { return SHAPE_TYPES.indexOf(t) >= 0; }
  function outlinable(t) { return t !== "Image" && t !== "Group"; }
  function noFill() {
    ST.setRepeat("No fill", noFill);
    onSelected(fillable, null, function (s) { s.fill.clear(); }, function (n) {
      ST.toast("Removed the fill from " + ST.plural(n, "shape") + ".");
    });
  }
  function noOutline() {
    ST.setRepeat("No outline", noOutline);
    onSelected(outlinable, null, function (s) { s.lineFormat.visible = false; }, function (n) {
      ST.toast("Removed the outline from " + ST.plural(n, "shape") + ".");
    });
  }
  function setWeight(v) {
    var w = +v;
    ST.setRepeat("Outline " + w + " pt", function () { setWeight(v); });
    onSelected(outlinable, null, function (s) { s.lineFormat.visible = true; s.lineFormat.weight = w; }, function (n) {
      ST.toast("Set a " + w + " pt outline on " + ST.plural(n, "shape") + ".");
    });
  }
  // Fill colour becomes the outline colour and the other way round. A side that is off turns
  // the other side off. Gradient, picture and pattern fills are left as they are.
  function swap() {
    ST.setRepeat("Swap fill and outline", swap);
    onSelected(fillable, function (s) { s.fill.load("type,foregroundColor"); s.lineFormat.load("visible,color"); }, function (s) {
      var f = s.fill, l = s.lineFormat, solid = f.type === "Solid", none = f.type === "NoFill";
      if (!solid && !none) return false;
      var fillHex = solid ? f.foregroundColor : null, lineHex = l.visible ? l.color : null;
      if (!fillHex && !lineHex) return false;
      if (lineHex) f.setSolidColor(lineHex); else f.clear();
      if (fillHex) { l.visible = true; l.color = fillHex; } else l.visible = false;
    }, function (n, skipped) {
      var note = skipped ? " Left " + ST.plural(skipped, "shape") + " as it was, because only solid fills and outlines swap." : "";
      if (!n) { ST.toast("Nothing to swap. Only solid fills and outlines swap.", true); return; }
      ST.toast("Swapped the fill and outline of " + ST.plural(n, "shape") + "." + note);
    });
  }

  function applyText(context, c) {
    var tagKey = ST.textStyles ? ST.textStyles.shapeTag : "SLIDETOOLS_USES";
    var range = context.presentation.getSelectedTextRangeOrNullObject();
    range.load("length");
    return context.sync().then(function () {
      var jobs = [];
      if (!range.isNullObject && range.length > 0) {
        jobs.push({ range: range, shape: range.getParentTextFrame().getParentShape() });
        return run(jobs);
      }
      var shapes = context.presentation.getSelectedShapes();
      shapes.load("items/type");
      return context.sync().then(function () {
        shapes.items.filter(function (s) { return SHAPE_TYPES.indexOf(s.type) >= 0; }).forEach(function (s) {
          jobs.push({ range: s.textFrame.textRange, shape: s });
        });
        if (!jobs.length) { ST.toast("Select some text, or a text box.", true); return; }
        return run(jobs);
      });
    });
    function run(jobs) {
      // Read each shape's style tag. If PowerPoint can't find the shape behind the
      // selected text, colour it as plain text.
      jobs.forEach(function (j) { j.tag = j.shape.tags.getItemOrNullObject(tagKey); j.tag.load("value"); });
      var batched = !!(ST.textStyles && ST.textStyles.recolorMany);
      // Each text's length and colour come in the same trip, for colouring them all together
      if (batched) jobs.forEach(function (j) { j.range.load("length"); j.range.font.load("color"); });
      return context.sync().catch(function () {
        // Without the extra reads, try the tags on their own, as before
        if (!batched) throw new Error("tags");
        batched = false;
        jobs.forEach(function (j) { j.tag = j.shape.tags.getItemOrNullObject(tagKey); j.tag.load("value"); });
        return context.sync();
      }).catch(function () {
        jobs.forEach(function (j) { j.tag = { isNullObject: true }; });
      }).then(function () {
        return batched ? together().catch(function (e) { if (window.console) console.error("Colour together, trying one by one:", e); return oneByOne(); }) : oneByOne();
      }).then(function (linked) {
        ST.toast("Coloured the text " + (c.name || c.hex) + "." + (linked ? " Styled text stays linked to its style." : ""));
      }, function (e) {
        // Name the PowerPoint call that refused, so a report can say exactly where it failed
        var where = e && e.debugInfo && e.debugInfo.errorLocation ? " (" + e.debugInfo.errorLocation + ")" : "";
        if (window.console) console.error(e);
        ST.toast("PowerPoint wouldn't colour this text" + where + ". " + ST.errorText(e), true);
      });
      // Plain text and styled text are coloured in one write for every shape
      function together() {
        var styled = jobs.filter(function (j) { return !j.tag.isNullObject && j.tag.value; });
        jobs.forEach(function (j) { if (styled.indexOf(j) < 0) j.range.font.color = c.hex; });
        var items = styled.map(function (j) { return { range: j.range, shape: j.shape, tagValue: j.tag.value }; });
        return ST.textStyles.recolorMany(context, items, c.hex).then(function (counts) {
          return context.sync().then(function () { return counts.reduce(function (a, b) { return a + b; }, 0); });
        });
      }
      function oneByOne() {
        var linked = 0, i = 0;
        function next() {
          if (i >= jobs.length) return Promise.resolve();
          var j = jobs[i++], tagValue = j.tag.isNullObject ? "" : j.tag.value;
          // Text without a Slide Tools style is coloured in one step. Styled text keeps its
          // link, and falls back to the plain colour if PowerPoint refuses the detailed edit.
          var plain = function () { j.range.font.color = c.hex; return context.sync().then(function () { return 0; }); };
          var step = ST.textStyles && tagValue
            ? ST.textStyles.recolor(context, j.range, j.shape, tagValue, c.hex).catch(plain)
            : plain();
          return step.then(function (n) { linked += n || 0; return next(); });
        }
        return next().then(function () { return linked; });
      }
    }
  }

  // ---------- Adding ----------
  function addColour(hex, name) {
    hex = norm(hex);
    if (!hex) { ST.toast("Use a hex code like #0071E3, or a colour name.", true); return; }
    if (palette.some(function (c) { return c.hex === hex; })) { ST.toast(hex + " is already in your colours.", true); return; }
    palette.push({ hex: hex, name: name || "" });
    save();
    ST.toast("Added " + hex + ".");
  }
  function addFromSelection() {
    if (!ST.needOffice()) return;
    ST.run(function (context) {
      var range = ST.supports("1.5") ? context.presentation.getSelectedTextRangeOrNullObject() : null;
      if (range) range.load("length");
      return context.sync().then(function () {
        if (range && !range.isNullObject && range.length > 0) {
          range.font.load("color");
          return context.sync().then(function () {
            var c = range.font.color;
            if (!c) { ST.toast("The selected text has more than one colour.", true); return; }
            var code = ST.styleCode;
            // Styled text carries a tiny hidden shift. Add the style's own colour instead where we can.
            var id = code ? code.decodeId(c) : 0, st = id && ST.textStyles && ST.textStyles.byId(id);
            addColour(st && code.base(c) === code.base(st.font.color) ? st.font.color : c);
          });
        }
        var shapes = context.presentation.getSelectedShapes();
        shapes.load("items/type");
        return context.sync().then(function () {
          var s = shapes.items.filter(function (x) { return SHAPE_TYPES.indexOf(x.type) >= 0; })[0];
          if (!s) { ST.toast("Select a shape or some text first.", true); return; }
          s.fill.load("type,foregroundColor");
          return context.sync().then(function () {
            if (s.fill.type !== "Solid") { ST.toast("That shape doesn't have a solid fill.", true); return; }
            addColour(s.fill.foregroundColor);
          });
        });
      });
    });
  }

  // PowerPoint lays Custom Colors out as rows of 10, padding empty slots with white.
  // A column whose slots are all filled is treated as a family (a colour and its tints);
  // everything else is a single colour. Empty white slots are dropped.
  // True when every colour in the list is a tint or shade of the same hue.
  function sameHue(col) {
    var hs = col.map(function (c) { return rgbToHsl(c.hex); });
    var grey = function (h) { return h[1] < 0.12; };
    if (hs.every(grey)) return true;
    if (hs.some(grey)) return false;
    return hs.every(function (h) { var d = Math.abs(h[0] - hs[0][0]); return Math.min(d, 360 - d) <= 18; });
  }
  function splitTemplate(list) {
    var COLS = 10, out = { singles: [], families: [], rows: 0 };
    var empty = function (c) { return !c || c.hex === "#FFFFFF"; };
    if (list.length < COLS * 2 || list.length % COLS) {
      out.singles = list.filter(function (c) { return list.length < COLS * 2 ? true : !empty(c); });
      return out;
    }
    var rows = list.length / COLS, famCols = [];
    for (var c = 0; c < COLS; c++) {
      var col = [];
      for (var r = 0; r < rows; r++) col.push(list[r * COLS + c]);
      if (col.every(function (x) { return !empty(x); }) && sameHue(col)) famCols.push(c);
    }
    for (var r2 = 0; r2 < rows; r2++) for (var c2 = 0; c2 < COLS; c2++) {
      var x = list[r2 * COLS + c2];
      if (famCols.indexOf(c2) < 0 && !empty(x)) out.singles.push(x);
    }
    out.families = famCols.map(function (fc) { var f = []; for (var r3 = 0; r3 < rows; r3++) f.push(list[r3 * COLS + fc]); return f; });
    out.rows = rows;
    return out;
  }
  ST._splitTemplate = splitTemplate; // exposed for testing

  // ---------- Rendering ----------
  function swatch(c, i) {
    var b = document.createElement("button");
    b.className = "swatch";
    b.style.background = c.hex;
    b.style.color = textOn(c.hex);
    b.title = (c.name ? c.name + "  " : "") + c.hex + ". Click to apply.";
    b.setAttribute("aria-label", b.title);
    b.addEventListener("click", function () {
      var target = ST.state.colTarget, go = function () { return applyColour(c, target); };
      ST.setRepeat(TARGET_NAMES[target] + " " + c.hex, go);
      go();
    });
    return b;
  }
  function render() {
    var themeRow = $("colTheme"), mine = $("colMine"), edit = $("colEdit");
    ST.emit("colours"); // other tools that offer these colours, such as Elements, follow along
    updateDatalist();
    if (!themeRow) return;
    ST.ui.mark($("colTarget"), ST.state.colTarget);
    $("colWeight").hidden = ST.state.colTarget !== "line";
    themeRow.innerHTML = ""; mine.innerHTML = ""; edit.innerHTML = "";
    // Base theme colours, then five rows of tints and shades under each, like PowerPoint.
    theme.forEach(function (c, i) { themeRow.appendChild(swatch(c, i)); });
    var tints = theme.map(variants), grid = $("colTints");
    grid.innerHTML = "";
    grid.style.gridTemplateColumns = "repeat(" + Math.max(1, theme.length) + ", 1fr)";
    themeRow.style.gridTemplateColumns = grid.style.gridTemplateColumns;
    for (var r = 0; r < 5; r++) tints.forEach(function (col) { if (col[r]) grid.appendChild(swatch(col[r])); });
    // Template colours: single colours in one row, then each family as a column with its tints.
    var split = splitTemplate(template), singles = $("colSingles"), fams = $("colFamilies");
    singles.innerHTML = ""; fams.innerHTML = "";
    split.singles.forEach(function (c) { singles.appendChild(swatch(c)); });
    fams.style.gridTemplateColumns = "repeat(" + Math.max(1, split.families.length) + ", 1fr)";
    for (var fr = 0; fr < split.rows; fr++) split.families.forEach(function (f) { if (f[fr]) fams.appendChild(swatch(f[fr])); });
    $("colSinglesLabel").hidden = !split.singles.length || !split.families.length;
    $("colFamiliesLabel").hidden = !split.families.length;
    // Tabs: hide Theme or Template when the deck doesn't have them.
    var tabs = { theme: theme.length > 0, template: template.length > 0, mine: true };
    var tab = tabs[ST.state.colTab] ? ST.state.colTab : (tabs.theme ? "theme" : tabs.template ? "template" : "mine");
    ST.ui.tabs($("colTabs"), tabs, tab);
    $("colThemeWrap").hidden = tab !== "theme";
    $("colTemplateWrap").hidden = tab !== "template";
    $("colMineWrap").hidden = tab !== "mine";
    if (!palette.length) mine.innerHTML = '<div class="muted-note">' + (loaded || !ST.inOffice ? "No colours yet. Add one below." : "Reading colours from this presentation.") + "</div>";
    palette.forEach(function (c, i) { mine.appendChild(swatch(c, i)); });
    palette.forEach(function (c, i) {
      var row = document.createElement("div");
      row.className = "col-row";
      row.innerHTML = '<span class="col-chip"></span><input type="text" maxlength="24" placeholder="Name"><span class="col-hex"></span>' +
        '<button class="icon-btn" title="Move up">&uarr;</button><button class="icon-btn" title="Move down">&darr;</button><button class="icon-btn" title="Remove">&times;</button>';
      row.querySelector(".col-chip").style.background = c.hex;
      row.querySelector(".col-hex").textContent = c.hex;
      var name = row.querySelector("input");
      name.value = c.name || "";
      name.addEventListener("change", function () { c.name = name.value.trim(); save(); });
      var btns = row.querySelectorAll(".icon-btn");
      btns[0].disabled = i === 0; btns[1].disabled = i === palette.length - 1;
      btns[0].addEventListener("click", function () { palette.splice(i - 1, 0, palette.splice(i, 1)[0]); save(); });
      btns[1].addEventListener("click", function () { palette.splice(i + 1, 0, palette.splice(i, 1)[0]); save(); });
      btns[2].addEventListener("click", function () { palette.splice(i, 1); save(); ST.toast("Removed " + c.hex + "."); });
      edit.appendChild(row);
    });
  }

  var MARKUP =
    '<div class="seg seg3" id="colTarget"></div>' +
    ST.ui.segHtml("colQuick", [["swap", "Swap", "Swap fill and outline colours"], ["nofill", "No fill", "Remove the fill"], ["noline", "No outline", "Remove the outline"]]) +
    ST.ui.segHtml("colWeight", WEIGHTS) +
    '<div class="seg col-tabs" id="colTabs"><button data-v="theme">Theme</button><button data-v="template">Template</button><button data-v="mine">Yours</button></div>' +
    '<div id="colThemeWrap" class="col-pane"><div class="theme-grid" id="colTheme"></div><div class="theme-grid tints" id="colTints"></div></div>' +
    '<div id="colTemplateWrap" class="col-pane" hidden>' +
      '<div class="sublabel" id="colSinglesLabel">Colours</div><div class="fixed-grid" id="colSingles"></div>' +
      '<div class="sublabel" id="colFamiliesLabel">Families</div><div class="theme-grid families" id="colFamilies"></div>' +
    '</div>' +
    '<div id="colMineWrap" class="col-pane" hidden>' +
      '<div class="fixed-grid" id="colMine"></div>' +
      '<div class="inline"><div class="color-field"><input type="color" id="colPick" value="#0071e3"><input type="text" id="colHex" placeholder="#0071E3"></div>' +
        '<button class="btn small" id="colAdd">Add</button></div>' +
      '<button class="btn small" id="colFromSel">Add from selection</button>' +
      '<div class="group-label" data-min="2">Edit your colours</div>' +
      '<div class="col-edit" id="colEdit" data-min="2"></div>' +
    '</div>';

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ST.ui.seg($("colTarget"), [["fill", "Fill"], ["line", "Outline"], ["text", "Text"]], function (v) { ST.state.colTarget = v; ST.save(); render(); });
    ST.ui.onSeg($("colQuick"), function (v) { if (v === "swap") swap(); else if (v === "nofill") noFill(); else noOutline(); });
    ST.ui.onSeg($("colWeight"), setWeight);
    ST.ui.onSeg($("colTabs"), function (v) { ST.state.colTab = v; ST.save(); render(); });
    var pick = $("colPick"), hex = $("colHex");
    pick.addEventListener("input", function () { hex.value = pick.value.toUpperCase(); });
    hex.addEventListener("input", function () { var c = norm(hex.value); if (c) pick.value = c.toLowerCase(); });
    $("colAdd").addEventListener("click", function () { addColour(hex.value || pick.value); hex.value = ""; });
    hex.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); addColour(hex.value); hex.value = ""; } });
    $("colFromSel").addEventListener("click", addFromSelection);
    ST.on("ready", ensure);
    ST.on("reset", render);
    render();
  }

  ST.registerTool({
    id: "colours",
    title: "Colours",
    icon: ICON,
    levels: [1, 2],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Applies theme, template and your own colours.", steps: ["Choose Fill, Outline or Text.", "Select shapes or text.", "Click a swatch, or Swap, No fill or No outline."] },
    build: build
  });

  // Share settings: colours are added by hex, and one already in the list is kept as it is
  function shared(c) { return { hex: c.hex, name: c.name || "" }; }
  ST.shareable({
    id: "colours", label: "Colours", order: 5,
    ensure: function () { return ensure(); }, list: function () { return palette; },
    put: function (list) { return ST._colours.put(list); },
    out: shared,
    make: shared,
    same: function (a, b) { return String(a.hex).toUpperCase() === String(b.hex).toUpperCase(); }
  });

  // Exposed for testing only
  ST._colours = { swap: swap, noFill: noFill, noOutline: noOutline, setWeight: setWeight, get: function () { return palette; }, theme: function () { return theme; }, template: function () { return template; }, put: function (list) { palette = cleaned(list); loaded = true; loading = Promise.resolve(list); return save(); }, ensure: function () { return ensure(); } };
})();
