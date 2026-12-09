/* Charts tool: named chart styles saved in the presentation, applied to the selected bar, line
   or combo chart. Each series has a role: a type (bar or line), an emphasis (accent, highlight,
   muted or dark) and an axis (main or second). One category can be highlighted, such as the
   current year. PowerPoint's add-in API can't format charts, so the chart part is rewritten in
   a slide rebuild (js/chartcore.js). The chart's data workbook is never changed. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$, esc = ST.esc, C = ST.chartCore, R = ST.rebuild;
  var STORE_KEY = "SLIDETOOLS_CHARTSTYLES";
  var CHART_TAG = "SLIDETOOLS_CHART";
  var EMPHASIS = [["auto", "Accent"], ["highlight", "Highlight"], ["muted", "Muted"], ["dark", "Dark"]];
  var SCHEME = /^(accent[1-6]|tx[12]|bg[12]|dk[12]|lt[12]|hlink|folHlink)(\/\d{1,3}(\/\d{1,3})?)?$/;

  // Lucide icon "chart-column" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 3v16a2 2 0 0 0 2 2h16" /><path d="M18 17V9" /><path d="M13 17V5" /><path d="M8 17v-3" /></svg>';

  var styles = [], stylesLoaded = false, editing = null;
  // The selected chart: { key, name, info, roles, highlight, styleId }. Kept until another chart
  // is selected, so selecting the same chart again needs no export.
  var current = null, reading = null, readTimer = null;

  // ---------- Saving styles in the presentation ----------
  function seed() { if (!styles.length) styles.push({ id: 1, name: "House", props: ST.deepCopy(C.DEFAULT_STYLE) }); }
  var loading = null;
  function ensureStyles() {
    if (loading) return loading;
    if (!ST.inOffice || !ST.supports("1.3")) { seed(); stylesLoaded = true; render(); loading = Promise.resolve(styles); return loading; }
    loading = ST.tagStore.get(STORE_KEY).then(function (v) { styles = v || []; }, function () {
      styles = [];
      ST.toast("Couldn't read the chart styles saved in this presentation.", true);
    }).then(function () { seed(); stylesLoaded = true; render(); return styles; });
    return loading;
  }
  function saveStyles() {
    render();
    if (!ST.inOffice || !ST.supports("1.3")) return Promise.resolve();
    return ST.tagStore.save(STORE_KEY, styles).catch(function (e) { ST.toast("Couldn't save chart styles: " + ST.reason(e), true); });
  }
  function byId(id) { return styles.filter(function (s) { return s.id === id; })[0]; }

  // ---------- Reading the selected chart ----------
  function parseTag(v) { try { var o = JSON.parse(v || "null"); return o && typeof o === "object" ? o : {}; } catch (e) { return {}; } }
  function keyOf(item) { return item ? [item.name, item.left, item.top, item.w, item.h].map(function (x) { return typeof x === "number" ? Math.round(x * 100) : x; }).join("|") : ""; }
  function boxOf(shape) { return { left: shape.left, top: shape.top, width: shape.width, height: shape.height, name: shape.name, id: shape.id }; }
  // The selected chart's frame and part on an exported slide
  function findChart(doc, extra, shape) {
    var el = R.matchShapes(doc, [boxOf(shape)], ["graphicFrame"])[0];
    return el ? C.chartsIn(doc, extra).filter(function (c) { return c.frame === el; })[0] || null : null;
  }
  function slideExtra(files) {
    var part = files.filter(function (f) { return /^ppt\/slides\/slide\d+\.xml$/.test(f.name); })[0];
    return { files: files, partName: part ? part.name : "" };
  }
  // Roles saved on the chart win, as long as they still fit its series
  function rolesFor(info, tag) {
    var start = C.defaultRoles(info);
    if (!tag.r || tag.r.length !== start.length) return start;
    return tag.r.map(function (r, i) { return { type: r.t === "line" ? "line" : "bar", axis: r.a === 2 ? 2 : 1, emphasis: r.e || start[i].emphasis }; });
  }

  function queueChart() {
    clearTimeout(readTimer);
    readTimer = setTimeout(function () { if (!ST.isOpen || ST.isOpen("charts")) refreshChart(); }, 150);
  }
  function refreshChart() {
    var sel = ST.selection, item = sel.items && sel.items[0];
    if (sel.kind !== "chart" || sel.count !== 1) { renderChart(); return; }
    var key = keyOf(item);
    if (current && current.key === key) { renderChart(); return; }
    if (!ST.inOffice || !R.supported()) { renderChart(); return; }
    if (reading) return;
    reading = key;
    renderChart();
    PowerPoint.run(function (context) {
      var shape = context.presentation.getSelectedShapes().getItemAt(0), tag = shape.tags.getItemOrNullObject(CHART_TAG);
      shape.load("id,name,left,top,width,height"); tag.load("value");
      return R.read(context, function (doc, extra) {
        extra = slideExtra(extra.files);
        var found = doc && findChart(doc, extra, shape), text = found && found.part && extra.files.filter(function (f) { return f.name === found.part; })[0];
        if (!text) { current = { key: key, name: shape.name, info: null }; return; }
        var info = C.info(new DOMParser().parseFromString(text.text, "application/xml")), saved = parseTag(tag.isNullObject ? null : tag.value);
        current = { key: key, name: shape.name, info: info, roles: rolesFor(info, saved), highlight: saved.h || { mode: "last" }, styleId: saved.s || 0,
                    title: typeof saved.t === "string" ? saved.t : info.title, unit: typeof saved.u === "string" ? saved.u : "" };
      });
    }).catch(function (e) {
      current = null;
      ST.toast("Couldn't read the chart: " + ST.reason(e), true);
    }).then(function () {
      var again = reading !== key || keyOf(ST.selection.items && ST.selection.items[0]) !== key;
      reading = null; renderChart();
      if (!editing) render(); // the tiles can show theme colours now the theme has been read
      if (again) refreshChart();
    });
  }

  // ---------- Formatting ----------
  function tagValue() {
    return JSON.stringify({ s: current.styleId || 0, h: current.highlight, t: current.title || "", u: current.unit || "", r: current.roles.map(function (r) { return { t: r.type, a: +r.axis, e: r.emphasis }; }) });
  }
  function apply(style) {
    if (!ST.needOffice()) return;
    if (!R.supported()) { ST.toast("This version of PowerPoint can't rebuild slides. It needs PowerPoint API 1.8.", true); return; }
    if (!current || !current.info || ST.selection.kind !== "chart") { ST.toast("Select a chart first.", true); return; }
    if (!current.info.supported) { ST.toast("Only bar, line and combo charts can be formatted.", true); return; }
    var target = current;
    ST.run(function (context) {
      return ST.confirmSwap("format this chart").then(function (ok) {
        if (!ok) return;
        target.styleId = style.id;
        // The roles go on the chart before the export, so the rebuilt slide carries them
        var shape = context.presentation.getSelectedShapes().getItemAt(0);
        shape.load("id,name,left,top,width,height");
        shape.tags.add(CHART_TAG, tagValue());
        var problem = null;
        return R.edit(context, function (doc, extra) {
          var found = findChart(doc, extra, shape), chartDoc = found && found.part && extra.part(found.part);
          if (!chartDoc) { problem = "Couldn't find the selected chart on the slide."; return { count: 0 }; }
          var r = C.format(chartDoc, style.props, target.roles, target.highlight);
          if (!r.ok) { problem = r.reason; return { count: 0 }; }
          target.info = C.info(chartDoc);
          // The title, unit line and side legend from an earlier format are replaced
          C.removeOverlay(doc, found.name);
          var box = R.readBox(found.frame);
          if (box) {
            var ov = C.overlay(box, { style: style.props, name: found.name, title: target.title, unit: target.unit, firstId: R.maxId(doc) + 1,
              series: target.info.series.map(function (s, i) { return { name: s.name, type: r.types[i], colour: r.colours[i] }; }) });
            C.plotLayout(chartDoc, ov.plot);
            var after = found.frame.nextSibling;
            ov.xml.forEach(function (xml) {
              found.frame.parentNode.insertBefore(doc.importNode(new DOMParser().parseFromString(xml, "application/xml").documentElement, true), after);
            });
          }
          return { count: 1 };
        }).then(function () {
          if (problem) { ST.toast(problem + " Nothing was changed.", true); return; }
          renderChart();
          ST.toast("Formatted " + target.name + " with " + style.name + ".");
        });
      });
    });
  }

  // ---------- Panel ----------
  function options(list, value) {
    return list.map(function (o) { return '<option value="' + o[0] + '"' + (String(o[0]) === String(value) ? " selected" : "") + ">" + esc(o[1]) + "</option>"; }).join("");
  }
  function renderChart() {
    var status = $("chStatus"), box = $("chSeries");
    if (!status) return;
    var sel = ST.selection, I = current && current.info;
    box.innerHTML = "";
    $("chHighlight").disabled = true;
    $("chTitle").disabled = $("chUnit").disabled = true;
    if (sel.kind !== "chart" || sel.count !== 1) { status.textContent = "Select a bar, line or combo chart."; return; }
    if (reading || !current) { status.textContent = "Reading the chart."; return; }
    if (!I) { status.textContent = "This chart's data is linked to another file, or the chart couldn't be read."; return; }
    if (!I.supported) { status.textContent = current.name + ": only bar, line and combo charts can be formatted."; return; }
    var used = byId(current.styleId);
    status.innerHTML = "<b>" + esc(current.name) + "</b><span>" + I.series.length + " series, " + I.categories.length + " categories" + (used ? ", style " + esc(used.name) : "") + "</span>";
    I.series.forEach(function (s, i) {
      var r = current.roles[i], row = ST.html('<div class="chart-series"><span class="chart-series-name" title="' + esc(s.name) + '">' + esc(s.name) + "</span>" +
        '<select data-k="type" aria-label="Type">' + options([["bar", "Bar"], ["line", "Line"]], r.type) + "</select>" +
        '<select data-k="emphasis" aria-label="Colour">' + options(EMPHASIS, r.emphasis) + "</select>" +
        '<select data-k="axis" aria-label="Axis">' + options([[1, "Left axis"], [2, "Right axis"]], r.axis) + "</select></div>");
      Array.prototype.forEach.call(row.querySelectorAll("select"), function (el) {
        el.addEventListener("change", function () { r[el.getAttribute("data-k")] = el.getAttribute("data-k") === "axis" ? +el.value : el.value; });
      });
      box.appendChild(row);
    });
    var h = current.highlight || { mode: "last" }, hl = $("chHighlight");
    hl.innerHTML = options([["last", "Last category"], ["none", "None"]].concat(I.categories.map(function (c, i) { return ["cat" + i, c]; })), h.mode === "cat" ? "cat" + h.cat : h.mode);
    hl.disabled = false;
    $("chTitle").value = current.title || ""; $("chUnit").value = current.unit || "";
    $("chTitle").disabled = $("chUnit").disabled = false;
  }

  function summary(P) {
    return [P.font || "Theme font", P.grid ? "dotted grid" : "no grid", "gap " + P.gap + "%", P.legend === "none" ? "no legend" : P.legend === "side" ? "legend at the side" : "legend " + P.legend].join(", ");
  }
  function tile(P) {
    var col = function (spec, fallback) { return ST.theme.preview(spec) || fallback; };
    return [0.55, 0.75, 0.65, 1].map(function (h, i) {
      return '<i style="height:' + Math.round(h * 100) + "%;background:" + (i === 3 ? col(P.highlight, "var(--accent)") : col(P.muted, "var(--line)")) + '"></i>';
    }).join("");
  }
  function render() {
    var list = $("chList");
    if (!list) return;
    list.innerHTML = "";
    if (!stylesLoaded && ST.inOffice) { list.innerHTML = '<div class="muted-note">Reading chart styles from this presentation.</div>'; return; }
    styles.forEach(function (s) {
      var t = document.createElement("span");
      t.className = "shape-tile chart-tile"; t.innerHTML = tile(s.props);
      ST.ui.styleRow(list, { name: s.name, summary: summary(s.props), title: "Format the selected chart with this style", tile: t, editMin: 2,
        onApply: function () {
          var sid = s.id;
          ST.setRepeat("Apply chart style " + s.name, function () { var cur = byId(sid); if (cur) apply(cur); });
          apply(s);
        },
        onEdit: function () { editing = editing === s.id ? null : s.id; render(); } });
      if (editing === s.id) {
        var holder = document.createElement("div");
        holder.innerHTML = editorMarkup(s);
        list.appendChild(holder);
        wireEditor(s);
      }
    });
  }

  // ---------- Editor ----------
  var onOff = ST.ui.onOff, colour = function (id, value) { return ST.ui.colourField(id, value); };
  function text(id, label, value, extra) { return "<label>" + label + '<input type="text" id="' + id + '" value="' + esc(value) + '"' + (extra || "") + "></label>"; }
  function editorMarkup(s) {
    var P = Object.assign({}, C.DEFAULT_STYLE, s.props);
    return '<div class="style-editor chart-editor">' +
      '<label class="field">Style name<input type="text" id="chName" maxlength="32" value="' + esc(s.name) + '"></label>' +
      '<div class="group-label label-row">Colours' + ST.info("A colour is a hex value such as #C00000, or a theme colour such as accent1. Add /50 for a darker shade (50% brightness) or /60/40 for a lighter one. Theme colours follow the presentation's theme.", "About chart colours") + "</div>" +
      '<div class="prop-grid">' +
        "<label>Highlight" + colour("chHi", P.highlight) + "</label>" +
        "<label>Muted" + colour("chMuted", P.muted) + "</label>" +
        "<label>Dark" + colour("chDark", P.dark) + "</label>" +
        text("chAccents", "Accent order", P.accents.join(", ")) + "</div>" +
      '<div class="group-label">Text</div><div class="prop-grid">' +
        text("chFont", "Font", P.font, ' list="fontList"') + text("chSize", "Base size (pt)", P.size, ' inputmode="decimal"') + text("chTitleSize", "Title size (pt)", P.titleSize, ' inputmode="decimal"') +
        "<label>Colour" + colour("chText", P.text) + "</label>" +
        "<label>Bold category labels" + onOff("chCatBold", P.catBold) + "</label></div>" +
      '<div class="group-label">Gridlines and axes</div><div class="prop-grid">' +
        "<label>Gridlines" + onOff("chGrid", P.grid) + "</label>" +
        '<label>Gridline dash<select id="chGridDash">' + options([["sysDot", "Dotted"], ["dash", "Dashed"], ["solid", "Solid"]], P.gridDash) + "</select></label>" +
        text("chGridW", "Gridline weight (pt)", P.gridWidth, ' inputmode="decimal"') +
        "<label>Gridline colour" + colour("chGridC", P.gridColour) + "</label>" +
        "<label>Category baseline" + onOff("chBase", P.baseline) + "</label>" +
        text("chBaseW", "Baseline weight (pt)", P.baseWidth, ' inputmode="decimal"') +
        "<label>Baseline colour" + colour("chBaseC", P.baseColour) + "</label>" +
        text("chFmt", "Left axis format", P.numFmt) + text("chFmt2", "Right axis format", P.numFmt2) + "</div>" +
      '<div class="group-label">Bars and lines</div><div class="prop-grid">' +
        text("chGap", "Gap between bars (%)", P.gap, ' inputmode="numeric"') + text("chOverlap", "Overlap (%)", P.overlap, ' inputmode="numeric"') +
        "<label>Edges between stacked bars" + onOff("chSeg", P.segLine) + "</label>" +
        "<label>Edge colour" + colour("chSegC", P.segColour) + "</label>" +
        text("chLineW", "Line width (pt)", P.lineWidth, ' inputmode="decimal"') +
        "<label>Markers" + onOff("chMarkers", P.markers) + "</label>" +
        "<label>Smooth lines" + onOff("chSmooth", P.smooth) + "</label></div>" +
      '<div class="group-label">Labels and legend</div><div class="prop-grid">' +
        '<label>Data labels<select id="chLabels">' + options([["none", "None"], ["end", "At the end"], ["inside", "Inside"]], P.labels) + "</select></label>" +
        '<label>Legend<select id="chLegend">' + options([["side", "Side"], ["bottom", "Bottom"], ["top", "Top"], ["none", "None"]], P.legend) + "</select></label>" +
        '<label>Legend columns<select id="chLegendCols">' + options([[1, "1"], [2, "2"], [3, "3"], [4, "4"]], P.legendColumns) + "</select></label></div>" +
      '<div class="btn-row"><button class="btn" id="chCancel">Cancel</button><button class="btn primary" id="chSave">Save</button></div>' +
      '<div class="btn-row"><button class="btn small" id="chDup">Duplicate</button><button class="btn small danger" id="chDel">Delete</button></div></div>';
  }
  function wireEditor(s) {
    ST.ui.wireColours(document.querySelector(".chart-editor"));
    $("chCancel").addEventListener("click", function () { editing = null; render(); });
    $("chSave").addEventListener("click", function () { saveEditor(s); });
    $("chDup").addEventListener("click", function () {
      var copy = { id: ST.nextId(styles), name: (s.name + " copy").slice(0, 32), props: ST.deepCopy(s.props) };
      styles.push(copy); editing = copy.id; saveStyles();
    });
    $("chDel").addEventListener("click", function () {
      if (styles.length === 1) { ST.toast("Keep at least one chart style.", true); return; }
      styles = styles.filter(function (x) { return x !== s; }); editing = null; saveStyles();
      ST.toast("Deleted " + s.name + ". Charts that used it keep their formatting.");
    });
  }
  function num(id, fallback, max) { var v = ST.evaluate($(id).value, null, null); return v === null || v < 0 ? fallback : Math.min(max || 1e6, Math.round(v * 100) / 100); }
  // A colour box: hex, or a theme colour with optional shades. Anything else is marked and kept as before.
  function spec(id, fallback) {
    var el = $(id), v = el.value.trim().replace(/\s+/g, "");
    if (/^#?[0-9a-f]{6}$/i.test(v)) return ("#" + v.replace("#", "")).toUpperCase();
    if (SCHEME.test(v)) return v;
    el.classList.add("err");
    return fallback;
  }
  function saveEditor(s) {
    var P = Object.assign({}, C.DEFAULT_STYLE, ST.deepCopy(s.props)), name = $("chName").value.trim();
    if (!name) { ST.toast("Give the style a name.", true); return; }
    var accents = $("chAccents").value.split(/[,\s]+/).filter(function (a) { return a && (SCHEME.test(a) || /^#[0-9a-f]{6}$/i.test(a)); });
    P.highlight = spec("chHi", P.highlight); P.muted = spec("chMuted", P.muted); P.dark = spec("chDark", P.dark);
    P.accents = accents.length ? accents : P.accents;
    P.font = $("chFont").value.trim(); P.size = num("chSize", P.size, 72) || P.size; P.titleSize = num("chTitleSize", P.titleSize, 96) || P.titleSize; P.text = spec("chText", P.text);
    P.catBold = $("chCatBold").value === "1";
    P.grid = $("chGrid").value === "1"; P.gridDash = $("chGridDash").value; P.gridWidth = num("chGridW", P.gridWidth, 20) || 0.25; P.gridColour = spec("chGridC", P.gridColour);
    P.baseline = $("chBase").value === "1"; P.baseWidth = num("chBaseW", P.baseWidth, 20) || 0.25; P.baseColour = spec("chBaseC", P.baseColour);
    P.numFmt = $("chFmt").value.trim() || "General"; P.numFmt2 = $("chFmt2").value.trim() || "General";
    P.gap = Math.round(num("chGap", P.gap, 500)); P.overlap = Math.round(num("chOverlap", P.overlap, 100));
    P.segLine = $("chSeg").value === "1"; P.segColour = spec("chSegC", P.segColour);
    P.lineWidth = num("chLineW", P.lineWidth, 20) || 0.25; P.markers = $("chMarkers").value === "1"; P.smooth = $("chSmooth").value === "1";
    P.labels = $("chLabels").value; P.legend = $("chLegend").value; P.legendColumns = +$("chLegendCols").value || 2;
    if (document.querySelector(".chart-editor .err")) { ST.toast("Some colours weren't recognised. Use a hex value or a theme colour such as accent1/50.", true); return; }
    s.name = name; s.props = P; editing = null;
    saveStyles();
    ST.toast("Saved " + s.name + ". Click it to format the selected chart.");
  }
  function newStyle() {
    var id = ST.nextId(styles), s = { id: id, name: "Chart style " + id, props: ST.deepCopy(C.DEFAULT_STYLE) };
    styles.push(s); editing = s.id; render();
  }

  // ---------- Build ----------
  var MARKUP =
    '<div class="style-status" id="chStatus"></div>' +
    '<div class="row"><label class="field"><span class="label-row">Title' + ST.info("A text box at the chart's top left, in the style's title size and highlight colour. It replaces the chart's built-in title. Leave both boxes empty for no title.", "About the chart title") + '</span><input type="text" id="chTitle" placeholder="e.g. Investments"></label>' +
      '<label class="field">Unit line<input type="text" id="chUnit" placeholder="e.g. (MEUR)"></label></div>' +
    '<div class="sublabel label-row">Series' + ST.info("Each series is drawn as bars or a line. <b>Accent</b> takes the next colour in the style's accent order. <b>Highlight</b> colours the highlighted category and mutes the rest. <b>Right axis</b> puts a series on its own scale on the right, such as growth in percent.", "About series roles") + "</div>" +
    '<div class="chart-series-list" id="chSeries"></div>' +
    '<label class="field">Highlight<select id="chHighlight"></select></label>' +
    '<div class="group-label">Chart styles</div>' +
    '<div class="style-list" id="chList"></div>' +
    '<div class="btn-row" data-min="2"><button class="btn small" id="chNew">New style</button></div>';

  function build(body) {
    body.appendChild(ST.html(MARKUP));
    $("chNew").addEventListener("click", newStyle);
    $("chTitle").addEventListener("input", function () { if (current) current.title = $("chTitle").value; });
    $("chUnit").addEventListener("input", function () { if (current) current.unit = $("chUnit").value; });
    $("chHighlight").addEventListener("change", function () {
      if (!current) return;
      var v = $("chHighlight").value;
      current.highlight = /^cat\d+$/.test(v) ? { mode: "cat", cat: +v.slice(3) } : { mode: v };
    });
    ST.on("ready", ensureStyles);
    ST.on("selection", queueChart, "charts");
    ST.on("layout", queueChart, "charts");
    render();
    renderChart();
  }

  ST.registerTool({
    id: "charts",
    title: "Charts",
    icon: ICON,
    levels: [1, 2],
    defaultLevel: 1,
    tip: { what: "Formats a bar, line or combo chart to a style.", steps: ["Select a chart.", "Check each series' type, colour and axis.", "Click a style."] },
    build: build
  });

  // Exposed for testing only
  ST._charts = { ensure: ensureStyles, get: function () { return styles; }, current: function () { return current; } };
})();
