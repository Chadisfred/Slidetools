/* Chart XML. PowerPoint's add-in API can't read or change charts, so charts are edited as
   parts of an exported slide inside a slide rebuild (js/rebuild.js). Each chart is its own
   part (ppt/charts/chartN.xml) with its data in an embedded workbook, which is never changed. */
(function () {
  "use strict";

  var ST = window.ST, R = ST.rebuild;
  var NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  var TYPE_NAMES = { barChart: "bar", bar3DChart: "bar", lineChart: "line", line3DChart: "line", areaChart: "area", pieChart: "pie",
                     doughnutChart: "doughnut", scatterChart: "scatter", bubbleChart: "bubble", radarChart: "radar" };

  function textOf(files, name) { var f = files.filter(function (x) { return x.name === name; })[0]; return f ? f.text : null; }

  // The chart frames on a slide: [{ frame, id, name, part, data }]. part is the chart's part
  // name, data is true when the chart's workbook is inside the file (not linked to another file).
  function chartsIn(doc, extra) {
    var slideRels = R.relations(textOf(extra.files, R.relsPath(extra.partName)));
    return Array.prototype.filter.call(doc.getElementsByTagNameNS(R.NS_P, "graphicFrame"), function (fr) {
      return fr.getElementsByTagNameNS(NS_C, "chart").length > 0;
    }).map(function (fr) {
      var rid = fr.getElementsByTagNameNS(NS_C, "chart")[0].getAttributeNS(R.NS_R_DOC, "id");
      var rel = slideRels.filter(function (r) { return r.id === rid; })[0];
      var part = rel ? R.resolvePath(extra.partName, rel.target) : null;
      var pr = fr.getElementsByTagNameNS(R.NS_P, "cNvPr")[0];
      var data = part ? R.relations(textOf(extra.files, R.relsPath(part))).some(function (r) {
        return /\/package$/.test(r.type) && r.target && !/^[a-z]+:/i.test(r.target);
      }) : false;
      return { frame: fr, id: pr ? pr.getAttribute("id") : null, name: pr ? pr.getAttribute("name") : "Chart", part: part, data: data };
    });
  }

  function els(parent) { return Array.prototype.filter.call(parent.childNodes, function (n) { return n.nodeType === 1; }); }
  function val(parent, name) { var el = parent && R.kid(parent, NS_C, name); return el ? el.getAttribute("val") : null; }
  function isGroup(el) { return /Chart$/.test(el.localName); }
  function isAxis(el) { return /^(catAx|valAx|dateAx|serAx)$/.test(el.localName); }
  // Cached text of a ser's tx or the points of a cat cache, in index order
  function points(el) {
    var out = [];
    if (el) Array.prototype.forEach.call(el.getElementsByTagNameNS(NS_C, "pt"), function (pt) {
      var v = R.kid(pt, NS_C, "v"); out[+pt.getAttribute("idx")] = v ? v.textContent : "";
    });
    return out;
  }

  // What a chart holds. groups: [{ type, axis, stacked, series: [name] }] in file order.
  // series: every series sorted by its order value, which formatting never changes, so saved
  // roles line up with the same series after a series moves to another chart group.
  function info(chartDoc) {
    var plot = chartDoc.getElementsByTagNameNS(NS_C, "plotArea")[0], out = { groups: [], series: [], categories: [], supported: false, bars: 0, title: "" };
    var title = chartDoc.getElementsByTagNameNS(NS_C, "title")[0];
    if (title) out.title = Array.prototype.map.call(title.getElementsByTagNameNS(R.NS_A, "t"), function (t) { return t.textContent; }).join("").trim();
    if (!plot) return out;
    var groups = els(plot).filter(isGroup), first = null;
    groups.forEach(function (g) {
      var ax = R.kids(g, NS_C, "axId").map(function (a) { return a.getAttribute("val"); }).join();
      if (first === null) first = ax;
      var type = TYPE_NAMES[g.localName] || g.localName.replace(/Chart$/, ""), grouping = val(g, "grouping") || "";
      var entry = { type: type, axis: ax === first ? 1 : 2, stacked: /stacked/i.test(grouping), series: [] };
      R.kids(g, NS_C, "ser").forEach(function (s) {
        var name = points(R.kid(s, NS_C, "tx"))[0];
        name = name === undefined ? "Series" : name;
        entry.series.push(name);
        out.series.push({ name: name, type: type, axis: entry.axis, order: +(val(s, "order") || 0) });
        if (!out.categories.length) out.categories = points(R.kid(s, NS_C, "cat"));
        if (type === "bar") out.bars++;
      });
      out.groups.push(entry);
    });
    out.series.sort(function (a, b) { return a.order - b.order; });
    out.supported = groups.length > 0 && groups.every(function (g) { return g.localName === "barChart" || g.localName === "lineChart"; });
    return out;
  }
  // [{ type, series: [name] }] for each chart group
  function describe(chartDoc) { return info(chartDoc).groups.map(function (g) { return { type: g.type, series: g.series }; }); }

  // ---------- Formatting ----------
  // The schema order of child elements, so each element goes where PowerPoint expects it
  var ORDER = {};
  [["chartSpace", "date1904 lang roundedCorners AlternateContent style clrMapOvr pivotSource protection chart spPr txPr externalData printSettings userShapes extLst"],
   ["chart", "title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst"],
   ["plotArea", "layout GROUP AXIS dTable spPr extLst"],
   ["barChart", "barDir grouping varyColors ser dLbls gapWidth overlap serLines axId extLst"],
   ["lineChart", "grouping varyColors ser dLbls dropLines hiLowLines upDownBars marker smooth axId extLst"],
   ["barSer", "idx order tx spPr invertIfNegative pictureOptions dPt dLbls trendline errBars cat val shape extLst"],
   ["lineSer", "idx order tx spPr marker dPt dLbls trendline errBars cat val smooth extLst"],
   ["catAx", "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses auto lblAlgn lblOffset tickLblSkip tickMarkSkip noMultiLvlLbl extLst"],
   ["valAx", "axId scaling delete axPos majorGridlines minorGridlines title numFmt majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossBetween majorUnit minorUnit dispUnits extLst"],
   ["legend", "legendPos legendEntry layout overlay spPr txPr extLst"]
  ].forEach(function (o) { ORDER[o[0]] = o[1].split(" "); });
  function rank(kind, el) {
    var name = el.localName === "crossesAt" ? "crosses" : isGroup(el) ? "GROUP" : isAxis(el) ? "AXIS" : el.localName, i = ORDER[kind].indexOf(name);
    return i < 0 ? ORDER[kind].length : i;
  }
  var parser = null;
  function node(doc, xml) {
    parser = parser || new DOMParser();
    var wrap = parser.parseFromString('<c:w xmlns:c="' + NS_C + '" xmlns:a="' + R.NS_A + '" xmlns:r="' + R.NS_R_DOC + '">' + xml + "</c:w>", "application/xml").documentElement;
    return doc.importNode(els(wrap)[0], true);
  }
  // Puts a child in schema order, after taking out any it replaces
  function insert(parent, kind, child) {
    var r = rank(kind, child), before = els(parent).filter(function (el) { return rank(kind, el) > r; })[0];
    parent.insertBefore(child, before || null);
    return child;
  }
  // Replaces the children called name with the given XML (one string, a list, or null for none)
  function put(parent, kind, name, xml) {
    R.kids(parent, NS_C, name).forEach(function (n) { parent.removeChild(n); });
    [].concat(xml === null || xml === undefined ? [] : xml).forEach(function (x) { insert(parent, kind, node(parent.ownerDocument, x)); });
  }
  function v(name, value) { return "<c:" + name + ' val="' + ST.esc(value) + '"/>'; }

  // The house style: past years muted, the current year in the accent, a dark growth line on a
  // second axis, dotted grey gridlines and a solid baseline. Colours are theme slots, so charts
  // follow the theme.
  var DEFAULT_STYLE = {
    font: "Avenir Next LT Pro", size: 10, titleSize: 14, text: "tx1", catBold: true,
    accents: ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"],
    highlight: "accent1", muted: "bg1/85", dark: "accent1/50",
    grid: true, gridDash: "sysDot", gridWidth: 0.75, gridColour: "bg1/65",
    baseline: true, baseWidth: 1, baseColour: "tx1",
    numFmt: "#,##0", numFmt2: "0%",
    gap: 60, overlap: 0, segLine: true, segColour: "bg1", segWidth: 0.75,
    lineWidth: 2.25, markers: false, smooth: false,
    labels: "none", legend: "side", legendColumns: 2
  };
  // Starting roles: one bar series is the highlight, lines are dark, the rest take accents in turn
  function defaultRoles(chart) {
    return chart.series.map(function (s) {
      return { type: s.type === "line" ? "line" : "bar", axis: s.axis, emphasis: s.type === "line" && chart.bars ? "dark" : s.type === "bar" && chart.bars === 1 ? "highlight" : "auto" };
    });
  }

  function textXml(st, bold) {
    var font = st.font ? '<a:latin typeface="' + ST.esc(st.font) + '"/><a:cs typeface="' + ST.esc(st.font) + '"/>' : "";
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + Math.round((+st.size || 12) * 100) + '" b="' + (bold ? 1 : 0) + '">' +
      R.solidXml(R.specXml(st.text)) + font + '</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>';
  }
  function spXml(fill, line) { return "<c:spPr>" + (fill === undefined ? "" : R.solidXml(fill)) + (line || "<a:ln><a:noFill/></a:ln>") + "</c:spPr>"; }
  function numXml(code) { return '<c:numFmt formatCode="' + ST.esc(code || "General") + '" sourceLinked="0"/>'; }

  // Formats a chart part to a style. roles: one per series in info().series order, each
  // { type: "bar" or "line", axis: 1 or 2, emphasis: "auto", "highlight", "muted" or "dark" }.
  // highlight: { mode: "last", "none" or "cat", cat: category index }. Series move between bar
  // and line groups as their roles ask, with a second axis added or removed as needed.
  function format(chartDoc, style, roles, highlight) {
    var st = Object.assign({}, DEFAULT_STYLE, style || {}), chart = info(chartDoc);
    if (!chart.supported) return { ok: false, reason: "Only bar, line and combo charts can be formatted." };
    var start = defaultRoles(chart);
    roles = chart.series.map(function (s, i) { return (roles && roles[i]) || start[i]; });
    if (!roles.some(function (r) { return +r.axis !== 2; })) roles = roles.map(function (r) { return Object.assign({}, r, { axis: 1 }); });
    var doc = chartDoc, space = doc.documentElement, chartEl = R.kid(space, NS_C, "chart"), plot = R.kid(chartEl, NS_C, "plotArea");
    var groups = els(plot).filter(isGroup), axes = els(plot).filter(isAxis);
    var axisById = {}; axes.forEach(function (a) { axisById[val(a, "axId")] = a; });
    var pairOf = function (g) { return R.kids(g, NS_C, "axId").map(function (a) { return a.getAttribute("val"); }); };
    var pair1 = pairOf(groups[0]), pair2 = null;
    groups.forEach(function (g) { var p = pairOf(g); if (p.join() !== pair1.join() && !pair2) pair2 = p; });
    var barTpl = groups.filter(function (g) { return g.localName === "barChart"; })[0], lineTpl = groups.filter(function (g) { return g.localName === "lineChart"; })[0];
    var barDir = val(barTpl, "barDir") || "col", barGrouping = val(barTpl, "grouping") || "clustered", stacked = /stacked/i.test(barGrouping);

    // Series in order value order, matched to their roles, then the old groups come out
    var sers = [];
    groups.forEach(function (g) { R.kids(g, NS_C, "ser").forEach(function (s) { sers.push(s); }); });
    sers.sort(function (a, b) { return +(val(a, "order") || 0) - +(val(b, "order") || 0); });
    groups.forEach(function (g) { plot.removeChild(g); });

    // A second axis pair when a series needs one, and none when nothing uses it
    var want2 = roles.some(function (r) { return +r.axis === 2; });
    if (want2 && !pair2) {
      var ids = Object.keys(axisById).map(Number), id = Math.max.apply(null, ids.concat([50000000])) + 1;
      pair2 = [String(id), String(id + 1)];
      var catAx2 = node(doc, "<c:catAx>" + v("axId", pair2[0]) + "<c:scaling>" + v("orientation", "minMax") + "</c:scaling>" + v("delete", 1) + v("axPos", barDir === "bar" ? "l" : "b") +
        v("majorTickMark", "none") + v("minorTickMark", "none") + v("tickLblPos", "nextTo") + v("crossAx", pair2[1]) + v("crosses", "autoZero") + v("auto", 1) + v("lblAlgn", "ctr") + v("lblOffset", 100) + v("noMultiLvlLbl", 0) + "</c:catAx>");
      var valAx2 = node(doc, "<c:valAx>" + v("axId", pair2[1]) + "<c:scaling>" + v("orientation", "minMax") + "</c:scaling>" + v("delete", 0) + v("axPos", barDir === "bar" ? "t" : "r") +
        v("majorTickMark", "none") + v("minorTickMark", "none") + v("tickLblPos", "nextTo") + v("crossAx", pair2[0]) + v("crosses", "max") + v("crossBetween", "between") + "</c:valAx>");
      insert(plot, "plotArea", catAx2); insert(plot, "plotArea", valAx2);
      axisById[pair2[0]] = catAx2; axisById[pair2[1]] = valAx2;
    }
    if (!want2 && pair2) { pair2.forEach(function (id) { if (axisById[id]) plot.removeChild(axisById[id]); delete axisById[id]; }); pair2 = null; }

    // New chart groups: bars before lines, main axis before second
    var total = sers.length, hiIdx = !highlight || highlight.mode === "none" ? -1 : highlight.mode === "cat" ? +highlight.cat : chart.categories.length - 1;
    var accent = 0, colours = [], labelPos = { bar: { end: stacked ? "ctr" : "outEnd", inside: stacked ? "ctr" : "inEnd" }, line: { end: "t", inside: "ctr" } };
    [["bar", 1], ["bar", 2], ["line", 1], ["line", 2]].forEach(function (key) {
      var mine = sers.filter(function (s, i) { return roles[i].type === key[0] && (+roles[i].axis === 2 ? 2 : 1) === key[1]; });
      if (!mine.length) return;
      var bar = key[0] === "bar", pair = key[1] === 2 ? pair2 : pair1;
      var lineGrouping = val(lineTpl, "grouping") || "standard";
      var g = node(doc, bar ? "<c:barChart>" + v("barDir", barDir) + v("grouping", barGrouping) + v("varyColors", 0) + "</c:barChart>" : "<c:lineChart>" + v("grouping", lineGrouping) + v("varyColors", 0) + "</c:lineChart>");
      mine.forEach(function (s) { insert(g, key[0] + "Chart", s); });
      if (bar) { put(g, "barChart", "gapWidth", v("gapWidth", Math.round(+st.gap))); put(g, "barChart", "overlap", v("overlap", stacked ? 100 : Math.round(+st.overlap || 0))); }
      else put(g, "lineChart", "marker", v("marker", 1));
      put(g, key[0] + "Chart", "axId", [v("axId", pair[0]), v("axId", pair[1])]);
      insert(plot, "plotArea", g);
    });

    // Each series: colour from its role, highlighted point, line or bar look, data labels
    sers.forEach(function (s, i) {
      var r = roles[i], bar = r.type === "bar", kind = bar ? "barSer" : "lineSer";
      ["spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "marker", "smooth", "shape"].forEach(function (n) { put(s, kind, n, null); });
      var spec = r.emphasis === "highlight" ? st.highlight : r.emphasis === "muted" ? st.muted : r.emphasis === "dark" ? st.dark : st.accents[accent++ % st.accents.length];
      colours[i] = spec;
      if (bar) {
        var edge = stacked && st.segLine ? R.lineXml(+st.segWidth * R.EMU, R.specXml(st.segColour)) : null;
        var point = r.emphasis === "highlight" && hiIdx >= 0;
        put(s, kind, "spPr", spXml(R.specXml(point ? st.muted : spec), edge));
        put(s, kind, "invertIfNegative", v("invertIfNegative", 0));
        if (point) put(s, kind, "dPt", "<c:dPt>" + v("idx", hiIdx) + v("invertIfNegative", 0) + v("bubble3D", 0) + spXml(R.specXml(spec), edge) + "</c:dPt>");
      } else {
        var w = Math.round(+st.lineWidth * R.EMU), colour = R.specXml(spec);
        put(s, kind, "spPr", '<c:spPr><a:ln w="' + w + '" cap="rnd">' + R.solidXml(colour) + "<a:round/></a:ln></c:spPr>");
        put(s, kind, "marker", st.markers ? "<c:marker>" + v("symbol", "circle") + v("size", 5) + spXml(colour) + "</c:marker>" : "<c:marker>" + v("symbol", "none") + "</c:marker>");
        put(s, kind, "smooth", v("smooth", st.smooth ? 1 : 0));
      }
      if (st.labels === "end" || st.labels === "inside") {
        put(s, kind, "dLbls", "<c:dLbls>" + numXml(+r.axis === 2 ? st.numFmt2 : st.numFmt) + "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>" + textXml(st, false) +
          v("dLblPos", labelPos[r.type][st.labels]) + v("showLegendKey", 0) + v("showVal", 1) + v("showCatName", 0) + v("showSerName", 0) + v("showPercent", 0) + v("showBubbleSize", 0) + "</c:dLbls>");
      }
    });

    // Axes: a baseline under the categories, no value axis line, no ticks, dotted gridlines on the main axis only
    function catAxis(a, main) {
      if (!a) return;
      if (!main) { put(a, "catAx", "delete", v("delete", 1)); return; }
      put(a, "catAx", "majorGridlines", null); put(a, "catAx", "minorGridlines", null);
      put(a, "catAx", "majorTickMark", v("majorTickMark", "none")); put(a, "catAx", "minorTickMark", v("minorTickMark", "none"));
      put(a, "catAx", "tickLblPos", v("tickLblPos", "low"));
      put(a, "catAx", "spPr", spXml(undefined, st.baseline ? R.lineXml(+st.baseWidth * R.EMU, R.specXml(st.baseColour)) : null));
      put(a, "catAx", "txPr", textXml(st, st.catBold));
    }
    function valAxis(a, main) {
      if (!a) return;
      var kind = a.localName === "valAx" ? "valAx" : "catAx";
      put(a, kind, "majorGridlines", main && st.grid ? "<c:majorGridlines>" + spXml(undefined, R.lineXml(+st.gridWidth * R.EMU, R.specXml(st.gridColour), st.gridDash)) + "</c:majorGridlines>" : null);
      put(a, kind, "minorGridlines", null);
      put(a, kind, "numFmt", numXml(main ? st.numFmt : st.numFmt2));
      put(a, kind, "majorTickMark", v("majorTickMark", "none")); put(a, kind, "minorTickMark", v("minorTickMark", "none"));
      put(a, kind, "tickLblPos", v("tickLblPos", "nextTo"));
      put(a, kind, "spPr", spXml(undefined, null));
      put(a, kind, "txPr", textXml(st, false));
    }
    catAxis(axisById[pair1[0]], true); valAxis(axisById[pair1[1]], true);
    if (pair2) { catAxis(axisById[pair2[0]], false); valAxis(axisById[pair2[1]], false); }

    // The built-in title goes (titles are text boxes), the legend shows when there is more than one series
    put(chartEl, "chart", "title", null);
    put(chartEl, "chart", "autoTitleDeleted", v("autoTitleDeleted", 1));
    put(chartEl, "chart", "legend", (st.legend === "bottom" || st.legend === "top") && total > 1 ?
      "<c:legend>" + v("legendPos", st.legend === "top" ? "t" : "b") + v("overlay", 0) + spXml(null) + textXml(st, false) + "</c:legend>" : null);
    put(plot, "plotArea", "spPr", spXml(null));
    put(space, "chartSpace", "roundedCorners", v("roundedCorners", 0));
    put(space, "chartSpace", "spPr", spXml(null));
    put(space, "chartSpace", "txPr", textXml(st, false));
    return { ok: true, series: total, colours: colours, types: roles.map(function (r) { return r.type; }) };
  }

  function summary(groups) {
    return groups.map(function (g) { return g.type + " with " + g.series.length + " series"; }).join(" and ") || "no series";
  }

  // ---------- Title, unit line and side legend ----------
  // These are slide shapes placed inside the chart's box, not chart parts, so they look the same
  // in every PowerPoint version. They are named after the chart so a new format replaces them.
  function overlayNames(chartName) { return [chartName + " title", chartName + " legend"]; }
  // Takes out the title and legend shapes an earlier format added for this chart
  function removeOverlay(doc, chartName) {
    var names = overlayNames(chartName), tree = doc.getElementsByTagNameNS(R.NS_P, "spTree")[0];
    if (!tree) return;
    els(tree).forEach(function (el) { var c = R.cNvPr(el); if (c && names.indexOf(c.getAttribute("name")) >= 0) tree.removeChild(el); });
  }
  // The plot area's place in the chart, as fractions of the chart's box, or null for automatic
  function plotLayout(chartDoc, f) {
    var plot = chartDoc.getElementsByTagNameNS(NS_C, "plotArea")[0];
    if (!plot) return;
    var r = function (n) { return Math.max(0, Math.min(1, Math.round(n * 10000) / 10000)); };
    put(plot, "plotArea", "layout", f ? "<c:layout><c:manualLayout>" + v("layoutTarget", "outer") + v("xMode", "edge") + v("yMode", "edge") +
      v("x", r(f.x)) + v("y", r(f.y)) + v("w", r(f.w)) + v("h", r(f.h)) + "</c:manualLayout></c:layout>" : "<c:layout/>");
  }
  // Works out the title, unit line and side legend for a chart box { left, top, width, height } in points.
  // o: { style, name (the chart's), title, unit, series: [{ name, type, colour (spec) }], firstId }.
  // Returns { plot (fractions for plotLayout, or null), xml: [group XML], used (ids taken) }.
  function overlay(box, o) {
    var st = Object.assign({}, DEFAULT_STYLE, o.style || {}), S = R.shapes, size = +st.size || 10, tSize = +st.titleSize || 14;
    var font = st.font || undefined, names = overlayNames(o.name), id = o.firstId, xml = [];
    var text = function (t, sz, bold, colour, b, anchor) {
      return S.sp(id++, "Text", b, { text: S.txBody([S.para([{ t: t, sz: sz, b: bold, c: colour, font: font }])], { l: 0, t: 0, r: 0, b: 0 }, anchor) });
    };
    // Title block at the top left
    var title = String(o.title || "").trim(), unit = String(o.unit || "").trim(), top = 0;
    if (title || unit) {
      var gid = id++, kids = [], y = box.top, hi = R.specXml(st.highlight);
      if (title) { kids.push(text(title, tSize, true, hi, { x: box.left, y: y, w: box.width, h: tSize * 1.25 })); y += tSize * 1.25; }
      if (unit) { kids.push(text(unit, size, false, hi, { x: box.left, y: y, w: box.width, h: size * 1.25 })); y += size * 1.25; }
      xml.push(S.group(gid, names[0], { x: box.left, y: box.top, w: box.width, h: y - box.top }, kids));
      top = y - box.top + size * 0.8;
    }
    // Side legend at the bottom right, filled row by row
    var series = o.series || [], side = st.legend === "side" && series.length > 1, legendW = 0;
    if (side) {
      var cols = Math.max(1, Math.min(4, Math.round(+st.legendColumns || 2), series.length)), rows = Math.ceil(series.length / cols);
      var sw = size * 0.8, rowH = size * 1.6, colGap = size, textGap = size * 0.5;
      var colW = sw + textGap + Math.max.apply(null, series.map(function (s) { return S.textW(s.name, size); })) + size;
      legendW = cols * colW + (cols - 1) * colGap;
      var x0 = box.left + box.width - legendW, y0 = box.top + box.height - size * 1.8 - rows * rowH;
      var lid = id++, items = [], tc = R.specXml(st.text);
      series.forEach(function (s, i) {
        var cx = x0 + (i % cols) * (colW + colGap), cy = y0 + Math.floor(i / cols) * rowH, lh = Math.max(1.5, Math.min(sw, +st.lineWidth || 2));
        var mark = s.type === "line" ? { x: cx, y: cy + (rowH - lh) / 2, w: sw, h: lh } : { x: cx, y: cy + (rowH - sw) / 2, w: sw, h: sw };
        items.push(S.sp(id++, "Key", mark, { fill: R.specXml(s.colour) }));
        items.push(text(s.name, size, false, tc, { x: cx + sw + textGap, y: cy, w: colW - sw - textGap, h: rowH }, "ctr"));
      });
      xml.push(S.group(lid, names[1], { x: x0, y: y0, w: legendW, h: rows * rowH }, items));
    }
    // The plot takes what is left: under the title, left of the legend, above a built-in legend
    var bottomRoom = (st.legend === "bottom" || st.legend === "top") && series.length > 1 ? size * 2.5 : 0;
    var plot = top || side ? {
      x: 0, y: (top + (st.legend === "top" ? bottomRoom : 0)) / box.height,
      w: side ? Math.max(0.3, (box.width - legendW - size * 2) / box.width) : 1,
      h: Math.max(0.3, (box.height - top - bottomRoom) / box.height)
    } : null;
    return { plot: plot, xml: xml, used: id - o.firstId };
  }

  // A check before chart formatting: rebuilds the selected slide with each chart part read and
  // written back unchanged, so PowerPoint can show whether charts come through a rebuild intact.
  function testRebuild() {
    if (!ST.needOffice()) return;
    if (!R.supported()) { ST.toast("This version of PowerPoint can't rebuild slides. It needs PowerPoint API 1.8.", true); return; }
    ST.run(function (context) {
      return ST.confirmSwap("test the charts on this slide").then(function (ok) {
        if (!ok) return;
        var found = [];
        return R.edit(context, function (doc, extra) {
          chartsIn(doc, extra).forEach(function (c) {
            var chartDoc = c.part && extra.part(c.part);
            if (chartDoc) found.push({ name: c.name, groups: describe(chartDoc), data: c.data });
          });
          return { count: found.length };
        }).then(function () {
          if (!found.length) { ST.toast("No chart on this slide, so nothing was changed.", true); return; }
          ST.sheet("Chart test", ST.html('<p class="sheet-text">The slide was rebuilt with its charts read and written back unchanged. Check that each chart looks the same, that you can select it, and that Edit Data opens its data.</p><ul class="sheet-text">' +
            found.map(function (c) { return "<li><b>" + ST.esc(c.name) + "</b>: " + ST.esc(summary(c.groups)) + (c.data ? ", data inside the file" : ", data linked to another file or missing") + "</li>"; }).join("") + "</ul>"));
        });
      });
    });
  }

  ST.chartCore = { NS_C: NS_C, chartsIn: chartsIn, info: info, describe: describe, format: format, defaultRoles: defaultRoles, DEFAULT_STYLE: DEFAULT_STYLE, ORDER: ORDER, overlay: overlay, removeOverlay: removeOverlay, plotLayout: plotLayout, testRebuild: testRebuild };
})();
