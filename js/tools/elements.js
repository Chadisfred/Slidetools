/* Elements tool (id "elements"): prebuilt design elements, dropped onto the slide as one group of
   shapes with the text inside each shape. Colours are theme colours, so an element follows the
   template it's placed in. The element replaces the selected shape at its size and position, or
   takes a typed width (g, col and the other grid names) at the grid area's top left.
   Add-ins can't set bullets or theme tints directly, so the group is written into the slide XML
   through the shared slide rebuild (js/rebuild.js), in memory. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$, R = ST.rebuild, PT = ST.PT;
  var NS_P = R.NS_P, NS_A = R.NS_A;
  var SHAPE_KINDS = ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"];
  // Lucide icon "layout-template" (ISC licence, see THIRD-PARTY-NOTICES.md)
  var ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect width="18" height="7" x="3" y="3" rx="1" /><rect width="9" height="7" x="3" y="14" rx="1" /><rect width="5" height="7" x="16" y="14" rx="1" /></svg>';

  var defaults = {
    elKind: "", elColor: "accent1", elColTab: "", elPlace: "selection", elW: "3col", elH: "",
    elStTitle: "Region name", elStValue: "+5.0%", elStArrow: true, elStSub: "Short summary of the change",
    elStBullets: "First point about the result\nSecond point", elStFootB: "120 units", elStFootN: "(15%)",
    elPtTitle: "Key insight", elPtBullets: "First point\nSecond point\nThird point", elPtLabel: "Action needed:", elPtFoot: "Next step",
    elBnNum: "75%", elBnLabel: "What the number measures", elBnNote: "A short note about where it comes from",
    elFdTitle: "Your headline here", elFdDir: "top", elFdAng: "0", elFdFrom: "25", elFdTo: "70", elFdText: "auto"
  };
  ST.addDefaults(defaults);

  var KINDS = [
    { id: "stat", name: "Stat card", tip: "A bordered card: a coloured header with a title and a value with an up or down arrow, a summary band, bullets and a footer figure." },
    { id: "pointer", name: "Pointer card", tip: "A dark header, a band of bullets and a light footer, joined by small pointers." },
    { id: "bignum", name: "Big number", tip: "A large figure in the theme colour with a label and a note, beside a colour bar." },
    { id: "fade", name: "Image fade", tip: "A picture with your colour fading over it, from solid to clear, and a headline in the solid part." }
  ];
  var COLORS = [["accent1", "Accent 1"], ["accent2", "Accent 2"], ["accent3", "Accent 3"], ["accent4", "Accent 4"], ["accent5", "Accent 5"], ["accent6", "Accent 6"], ["tx2", "Dark 2"], ["bg2", "Light 2"], ["#FFFFFF", "White"]];
  var themeHex = {}; // slot: "#RRGGBB", read from the presentation's theme for the chips

  // ---------- XML pieces (pure) ----------
  function e(pt) { return Math.round(pt * 12700); }
  function x(t) { return String(t).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  // A theme colour, optionally darker (lumMod) or lighter (lumMod plus lumOff)
  // slot: a theme slot such as accent1, or a colour such as #C00000 from the template or your colours.
  // Darker and lighter variants use the same lumMod and lumOff for both, like PowerPoint's own tints.
  function clr(slot, mod, off, alpha) {
    var fx = (mod ? '<a:lumMod val="' + mod + '"/>' : "") + (off ? '<a:lumOff val="' + off + '"/>' : "") + (alpha !== null && alpha !== undefined ? '<a:alpha val="' + alpha + '"/>' : "");
    if (/^#[0-9a-f]{6}$/i.test(slot)) return '<a:srgbClr val="' + slot.slice(1).toUpperCase() + '">' + fx + "</a:srgbClr>";
    return '<a:schemeClr val="' + slot + '">' + fx + "</a:schemeClr>";
  }
  function palette(slot) {
    return {
      dark: clr(slot, 75000), base: clr(slot), mid: clr(slot, 60000, 40000), light: clr(slot, 40000, 60000), pale: clr(slot, 20000, 80000),
      // White is always white: some templates set the theme's Light 1 to a grey or map it to a dark colour
      grey: clr("bg1", 95000), rule: clr("bg1", 75000), white: '<a:srgbClr val="FFFFFF"/>', text: clr("tx1"), soft: clr("tx1", 65000, 35000),
      // See-through bands, so a picture or texture behind the card shows a little
      tint: clr(slot, null, null, 30000), mist: '<a:srgbClr val="FFFFFF"><a:alpha val="90000"/></a:srgbClr>'
    };
  }
  // runs: [{ t, b, i, sz, c (colour XML), mj (heading font) }]
  function para(runs, o) {
    o = o || {};
    var ppr = "";
    var attrs = (o.align ? ' algn="' + o.align + '"' : "") + (o.bullet ? ' marL="' + e(o.marL) + '" indent="' + e(-o.marL) + '"' : ' marL="0" indent="0"');
    var inner = (o.spcBef ? '<a:spcBef><a:spcPts val="' + Math.round(o.spcBef * 100) + '"/></a:spcBef>' : "") +
      (o.bullet ? '<a:buClr>' + o.bullet.c + '</a:buClr><a:buSzPct val="100000"/><a:buFont typeface="Arial"/><a:buChar char="' + o.bullet.ch + '"/>' : "<a:buNone/>");
    ppr = "<a:pPr" + attrs + ">" + inner + "</a:pPr>";
    var body = runs.map(function (r) {
      var rpr = '<a:rPr lang="en-US" sz="' + Math.round(r.sz * 100) + '"' + (r.b ? ' b="1"' : ' b="0"') + (r.i ? ' i="1"' : "") + ' dirty="0"><a:solidFill>' + r.c + '</a:solidFill><a:latin typeface="' + (r.mj ? "+mj-lt" : "+mn-lt") + '"/></a:rPr>';
      return "<a:r>" + rpr + "<a:t>" + x(r.t) + "</a:t></a:r>";
    }).join("");
    var end = runs[0] ? '<a:endParaRPr lang="en-US" sz="' + Math.round(runs[0].sz * 100) + '" dirty="0"/>' : "";
    return "<a:p>" + ppr + body + end + "</a:p>";
  }
  function txBody(paras, inset, anchor) {
    return '<p:txBody><a:bodyPr wrap="square" lIns="' + e(inset.l) + '" tIns="' + e(inset.t) + '" rIns="' + e(inset.r) + '" bIns="' + e(inset.b) + '" anchor="' + (anchor || "t") + '" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>' + paras.join("") + "</p:txBody>";
  }
  function sp(id, name, b, o) {
    o = o || {};
    var xf = '<a:xfrm' + (o.rot ? ' rot="' + o.rot + '"' : "") + '><a:off x="' + e(b.x) + '" y="' + e(b.y) + '"/><a:ext cx="' + e(b.w) + '" cy="' + e(b.h) + '"/></a:xfrm>';
    var fill = o.fillXml || (o.fill ? "<a:solidFill>" + o.fill + "</a:solidFill>" : "<a:noFill/>");
    var tx = o.text || txBody([para([{ t: "", sz: 12, c: clr("tx1") }])], { l: 0, t: 0, r: 0, b: 0 });
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + x(name) + '"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr>' + xf + '<a:prstGeom prst="' + (o.geom || "rect") + '"><a:avLst/></a:prstGeom>' + fill + (o.line ? '<a:ln w="' + e(o.line.w) + '"><a:solidFill>' + o.line.c + "</a:solidFill></a:ln>" : "<a:ln><a:noFill/></a:ln>") + "</p:spPr>" + tx + "</p:sp>";
  }
  function group(id, name, b, kids) {
    return '<p:grpSp xmlns:p="' + NS_P + '" xmlns:a="' + NS_A + '"><p:nvGrpSpPr><p:cNvPr id="' + id + '" name="' + x(name) + '"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="' + e(b.x) + '" y="' + e(b.y) + '"/><a:ext cx="' + e(b.w) + '" cy="' + e(b.h) + '"/><a:chOff x="' + e(b.x) + '" y="' + e(b.y) + '"/><a:chExt cx="' + e(b.w) + '" cy="' + e(b.h) + '"/></a:xfrm></p:grpSpPr>' + kids.join("") + "</p:grpSp>";
  }

  // ---------- Text size estimates (pure) ----------
  // How tall wrapped text is. PowerPoint does the real wrapping; this keeps bands close to it.
  function linesFor(text, sz, width) {
    var perLine = Math.max(4, Math.floor(width / (sz * 0.5)));
    return String(text || "").split("\n").reduce(function (n, p) { return n + Math.max(1, Math.ceil(p.length / perLine)); }, 0);
  }
  function textH(text, sz, width) { return linesFor(text, sz, width) * sz * 1.2; }
  function bullets(text) { return String(text || "").split(/\r?\n/).map(function (s) { return s.replace(/^\s*[-•▪*]\s*/, "").trim(); }).filter(Boolean); }
  // The arrow for a value such as +7.0% or -2: up, down, flat for zero, none without a number
  function arrowFor(value) {
    var t = String(value || "").trim(), m = /^([+\-−])?\s*[^\d]*?(\d+(?:[.,]\d+)?)/.exec(t);
    if (!m) return "";
    if (m[1] === "+") return "▲";
    if (m[1] === "-" || m[1] === "−") return "▼";
    return parseFloat(m[2].replace(",", ".")) === 0 ? "▶" : "";
  }

  // ---------- Elements (pure) ----------
  // Each returns { name, kids: [xml], h } for a box { x, y, w, h (optional) }. ids: { next }.
  function scaleFor(w) { return Math.max(0.8, Math.min(1.6, w / 216)); }
  // Spreads extra height into the body band so the element fills a given height
  function fit(heights, body, total) {
    var sum = heights.reduce(function (a, b) { return a + b; }, 0);
    if (total && total > sum) heights[body] += total - sum;
    return heights;
  }
  function statCard(S, b, slot, ids) {
    var k = scaleFor(b.w), c = palette(slot), pad = Math.round(12 * k), W = b.w, inW = W - 2 * pad;
    var tSz = 22 * k, sSz = 14 * k, bSz = 14 * k, fSz = 14 * k, valW = Math.round(W * 0.38), gap = 8 * k;
    var arrow = S.elStArrow !== false ? arrowFor(S.elStValue) : "";
    var list = bullets(S.elStBullets), marL = 16 * k;
    var hHead = Math.max(textH(S.elStTitle, tSz, W - valW - 2 * pad), (arrow ? 2 : 1) * tSz * 1.2) + 2 * pad;
    var hSub = textH(S.elStSub, sSz, inW) + 2 * pad;
    var hList = list.reduce(function (n, t) { return n + textH(t, bSz, inW - marL) + gap; }, 0) - gap + 2.4 * pad;
    var hFoot = fSz * 1.2 + 2.4 * pad;
    var hs = fit([hHead, hSub, hList, hFoot], 2, b.h), y = b.y, kids = [];
    var inset = { l: pad, t: pad, r: pad, b: pad };
    kids.push(sp(ids.next++, "Header", { x: b.x, y: y, w: W, h: hs[0] }, { fill: c.dark, text: txBody([para([{ t: S.elStTitle, b: true, sz: tSz, c: c.white, mj: true }])], { l: pad, t: pad, r: valW, b: pad }) }));
    var valParas = [para([{ t: S.elStValue, b: true, sz: tSz, c: c.white, mj: true }], { align: "r" })];
    if (arrow) valParas.push(para([{ t: arrow, sz: tSz * 0.8, c: c.white }], { align: "r" }));
    kids.push(sp(ids.next++, "Value", { x: b.x + W - valW, y: y, w: valW, h: hs[0] }, { text: txBody(valParas, inset) }));
    y += hs[0];
    kids.push(sp(ids.next++, "Summary", { x: b.x, y: y, w: W, h: hs[1] }, { fill: c.tint, text: txBody([para([{ t: S.elStSub, i: true, sz: sSz, c: c.text }])], inset, "ctr") }));
    y += hs[1];
    kids.push(sp(ids.next++, "Points", { x: b.x, y: y, w: W, h: hs[2] }, { fill: c.mist, text: txBody(list.map(function (t, i) { return para([{ t: t, sz: bSz, c: c.text }], { bullet: { ch: "▪", c: c.dark }, marL: marL, spcBef: i ? gap : 0 }); }), { l: pad, t: pad * 1.2, r: pad, b: pad * 1.2 }) }));
    y += hs[2];
    var footTop = y;
    kids.push(sp(ids.next++, "Footer", { x: b.x, y: y, w: W, h: hs[3] }, { fill: c.mist, text: txBody([para([{ t: S.elStFootB, b: true, sz: fSz, c: c.text, mj: true }, { t: S.elStFootN ? " " + S.elStFootN : "", sz: fSz, c: c.text }].filter(function (r) { return r.t; }))], inset, "ctr") }));
    y += hs[3];
    // Rules between the bands in the header colour, as thick as the outline. They are drawn
    // after the bands, so no band covers half of a rule.
    var rule = Math.max(1, Math.round(k * 4) / 4 + 0.25);
    kids.push(sp(ids.next++, "Rule", { x: b.x, y: b.y + hs[0] + hs[1] - rule / 2, w: W, h: rule }, { fill: c.dark }));
    kids.push(sp(ids.next++, "Rule", { x: b.x, y: footTop - rule / 2, w: W, h: rule }, { fill: c.dark }));
    // An outline round the whole card, on top
    kids.push(sp(ids.next++, "Border", { x: b.x, y: b.y, w: W, h: y - b.y }, { line: { c: c.dark, w: rule } }));
    return { name: "Stat card", kids: kids, h: y - b.y };
  }
  function pointerCard(S, b, slot, ids) {
    var k = scaleFor(b.w), c = palette(slot), pad = Math.round(14 * k), W = b.w, inW = W - 2 * pad;
    var tSz = 22 * k, bSz = 16 * k, lSz = 11 * k, fSz = 16 * k, list = bullets(S.elPtBullets), marL = 16 * k;
    var hHead = textH(S.elPtTitle, tSz, inW) + 2 * pad;
    var hList = list.reduce(function (n, t) { return n + textH(t, bSz, inW - marL) + 10 * k; }, 0) + 2 * pad;
    var hFoot = (S.elPtLabel ? lSz * 1.2 : 0) + textH(S.elPtFoot, fSz, inW) + 2 * pad;
    var hs = fit([hHead, hList, hFoot], 1, b.h), y = b.y, kids = [], inset = { l: pad, t: pad, r: pad, b: pad };
    kids.push(sp(ids.next++, "Header", { x: b.x, y: y, w: W, h: hs[0] }, { fill: c.dark, text: txBody([para([{ t: S.elPtTitle, b: true, sz: tSz, c: c.white, mj: true }])], inset, "ctr") }));
    y += hs[0];
    var top2 = y;
    kids.push(sp(ids.next++, "Points", { x: b.x, y: y, w: W, h: hs[1] }, { fill: c.base, text: txBody(list.map(function (t, i) { return para([{ t: t, sz: bSz, c: c.white }], { bullet: { ch: "▪", c: c.white }, marL: marL, spcBef: i ? 10 * k : 0 }); }), { l: pad, t: pad * 1.2, r: pad, b: pad }) }));
    y += hs[1];
    var top3 = y, fp = [];
    if (S.elPtLabel) fp.push(para([{ t: S.elPtLabel, sz: lSz, c: c.text }]));
    fp.push(para([{ t: S.elPtFoot, b: true, sz: fSz, c: c.text, mj: true }]));
    kids.push(sp(ids.next++, "Footer", { x: b.x, y: y, w: W, h: hs[2] }, { fill: c.light, text: txBody(fp, { l: pad, t: pad * 1.2, r: pad, b: pad }) }));
    y += hs[2];
    // Small pointers: each band points down into the next one
    var pw = Math.round(16 * k), ph = Math.round(8 * k), px = b.x + pad + 4 * k;
    kids.push(sp(ids.next++, "Pointer", { x: px, y: top2, w: pw, h: ph }, { geom: "triangle", rot: 10800000, fill: c.dark }));
    kids.push(sp(ids.next++, "Pointer", { x: px, y: top3, w: pw, h: ph }, { geom: "triangle", rot: 10800000, fill: c.base }));
    return { name: "Pointer card", kids: kids, h: y - b.y };
  }
  function bigNumber(S, b, slot, ids) {
    var k = scaleFor(b.w), c = palette(slot), bar = Math.max(3, Math.round(4 * k)), gap = Math.round(12 * k), W = b.w, inW = W - bar - gap;
    // The number stays on one line: long figures get a smaller size
    var chars = Math.max(2, String(S.elBnNum || "").length), nSz = Math.min(54 * k, inW / (chars * 0.6)), lSz = 14 * k, tSz = 11 * k;
    var h = nSz * 1.1 + textH(S.elBnLabel, lSz, inW) + (S.elBnNote ? 4 * k + textH(S.elBnNote, tSz, inW) : 0);
    h = Math.max(h, b.h || 0);
    var ps = [para([{ t: S.elBnNum, b: true, sz: nSz, c: c.base, mj: true }]), para([{ t: S.elBnLabel, b: true, sz: lSz, c: c.text, mj: true }])];
    if (S.elBnNote) ps.push(para([{ t: S.elBnNote, sz: tSz, c: c.soft }], { spcBef: 4 * k }));
    return { name: "Big number", h: h, kids: [
      sp(ids.next++, "Bar", { x: b.x, y: b.y, w: bar, h: h }, { fill: c.base }),
      sp(ids.next++, "Number", { x: b.x + bar + gap, y: b.y, w: inW, h: h }, { text: txBody(ps, { l: 0, t: 0, r: 0, b: 0 }) })
    ] };
  }
  // Image fade: the picture, a shape over it in the colour going from solid to clear, and a headline
  // in the solid part. S._pic is { xml } for a picture already on the slide, or { rId, crop, iw, ih }
  // for a new one. S._dark says whether the headline is dark (on a light colour) or white.
  // The solid side as an angle clockwise from the top. Corners run corner to corner on any shape.
  var COMPASS = { top: 0, topright: 45, right: 90, bottomright: 135, bottom: 180, bottomleft: 225, left: 270, topleft: 315 };
  var COMPASS_NAMES = { top: "Top", topright: "Top right", right: "Right", bottomright: "Bottom right", bottom: "Bottom", bottomleft: "Bottom left", left: "Left", topleft: "Top left" };
  function angleOf(text) {
    var v = ST.evaluate(String(text === undefined || text === null ? "" : text).replace(/°/g, ""), {}, null);
    return v === null || !isFinite(v) ? null : ((Math.round(v) % 360) + 360) % 360;
  }
  function nearestPoint(deg) {
    var k = Math.round(deg / 45) % 8;
    return Object.keys(COMPASS).filter(function (key) { return COMPASS[key] === k * 45; })[0];
  }
  // { deg, scaled, point }: deg is the solid side, point the nearest compass key.
  function fadeAngle(S) {
    if (S.elFdDir === "angle") { var a = angleOf(S.elFdAng); a = a === null ? 0 : a; return { deg: a, scaled: false, point: nearestPoint(a) }; }
    var key = COMPASS[S.elFdDir] !== undefined ? S.elFdDir : "top";
    return { deg: COMPASS[key], scaled: COMPASS[key] % 90 !== 0, point: key };
  }
  function fadeFill(slot, from, to, deg, scaled) {
    var stop = function (pos, a) { return '<a:gs pos="' + Math.round(pos * 1000) + '">' + clr(slot, null, null, a) + "</a:gs>"; };
    var ang = ((deg + 90) % 360) * 60000;
    return '<a:gradFill rotWithShape="1"><a:gsLst>' + stop(0, 100000) + stop(from, 100000) + stop(to, 0) + stop(100, 0) + '</a:gsLst><a:lin ang="' + ang + '" scaled="' + (scaled ? 1 : 0) + '"/></a:gradFill>';
  }
  function picXml(id, b, pic) {
    var c = pic.crop || {}, r = function (k) { var v = Math.round((c[k] || 0) * 100000); return v ? " " + k + '="' + v + '"' : ""; };
    return '<p:pic xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:nvPicPr><p:cNvPr id="' + id + '" name="Picture"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="' + pic.rId + '"/><a:srcRect' + r("l") + r("t") + r("r") + r("b") + '/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="' + e(b.x) + '" y="' + e(b.y) + '"/><a:ext cx="' + e(b.w) + '" cy="' + e(b.h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
  }
  function fadeImage(S, b, slot, ids) {
    var pic = S._pic || {}, W = b.w, H = b.h || (pic.iw ? W * pic.ih / pic.iw : W * 0.75), box = { x: b.x, y: b.y, w: W, h: H };
    var fa = fadeAngle(S), dir = fa.point, from = +S.elFdFrom, to = +S.elFdTo;
    var k = scaleFor(Math.min(W, H * 1.4)), pad = Math.round(16 * k), tSz = 30 * k, kids = [];
    kids.push(pic.xml || picXml(ids.next++, box, pic));
    kids.push(sp(ids.next++, "Fade", box, { fillXml: fadeFill(slot, from, to, fa.deg, fa.scaled) }));
    // The headline sits in the solid part of the fade
    var cw = Math.max(W * 0.6, Math.min(W, tSz * 6)), ch = Math.min(H, Math.max(H * to / 100, tSz * 3));
    var tb = dir === "topleft" ? { x: b.x, y: b.y, w: cw, h: ch }
           : dir === "topright" ? { x: b.x + W - cw, y: b.y, w: cw, h: ch }
           : dir === "bottomleft" ? { x: b.x, y: b.y + H - ch, w: cw, h: ch }
           : dir === "bottomright" ? { x: b.x + W - cw, y: b.y + H - ch, w: cw, h: ch }
           : dir === "top" ? { x: b.x, y: b.y, w: W, h: Math.max(H * to / 100, tSz * 3) }
           : dir === "bottom" ? { x: b.x, y: b.y + H - Math.max(H * to / 100, tSz * 3), w: W, h: Math.max(H * to / 100, tSz * 3) }
           : dir === "left" ? { x: b.x, y: b.y, w: Math.max(W * to / 100, W * 0.45), h: H }
           : { x: b.x + W - Math.max(W * to / 100, W * 0.45), y: b.y, w: Math.max(W * to / 100, W * 0.45), h: H };
    var colour = S._dark === false ? '<a:srgbClr val="FFFFFF"/>' : clr("tx1");
    var lines = String(S.elFdTitle || "").split(/\r?\n/).map(function (t) { return para([{ t: t, b: true, sz: tSz, c: colour, mj: true }], /right$/.test(dir) && dir !== "right" ? { align: "r" } : {}); });
    kids.push(sp(ids.next++, "Headline", tb, { text: txBody(lines, { l: pad, t: pad, r: pad, b: pad }, /^bottom/.test(dir) ? "b" : "t") }));
    return { name: "Image fade", kids: kids, h: H };
  }
  var BUILDERS = { stat: statCard, pointer: pointerCard, bignum: bigNumber, fade: fadeImage };
  // The whole group's XML for a box. Returns { xml, name, h }.
  function elementXml(kind, S, box, slot, firstId) {
    var ids = { next: firstId + 1 }, built = BUILDERS[kind](S, box, slot, ids);
    var name = "Element " + built.name + " " + firstId;
    return { xml: group(firstId, name, { x: box.x, y: box.y, w: box.w, h: built.h }, built.kids), name: name, h: built.h, used: ids.next - firstId };
  }
  function maxId(doc) {
    var m = 1;
    Array.prototype.forEach.call(doc.getElementsByTagNameNS(NS_P, "cNvPr"), function (c) { m = Math.max(m, +c.getAttribute("id") || 0); });
    return m;
  }
  // The theme's colours, for the chips
  function readTheme(files) {
    var t = (files || []).filter(function (f) { return /^ppt\/theme\/theme\d+\.xml$/.test(f.name); })[0], out = {};
    if (!t) return out;
    var d = new DOMParser().parseFromString(t.text, "application/xml"), scheme = d.getElementsByTagNameNS(NS_A, "clrScheme")[0];
    if (!scheme) return out;
    var map = { accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6", dk2: "tx2", lt2: "bg2" };
    Array.prototype.forEach.call(scheme.childNodes, function (n) {
      if (n.nodeType !== 1 || !map[n.localName]) return;
      var v = n.getElementsByTagNameNS(NS_A, "srgbClr")[0], s = n.getElementsByTagNameNS(NS_A, "sysClr")[0];
      var hex = v ? v.getAttribute("val") : s ? s.getAttribute("lastClr") : null;
      if (hex) out[map[n.localName]] = "#" + hex.toUpperCase();
    });
    return out;
  }

  // ---------- Image fade helpers ----------
  var fadeFile = null; // the picture chosen in the panel, kept until another is chosen
  function hexOf(slot) { return /^#/.test(slot) ? slot : themeHex[slot] || null; }
  // Dark headline on a light colour, white on a dark one. Unknown colours get dark text.
  function titleDark(S) {
    if (S.elFdText === "dark") return true;
    if (S.elFdText === "light") return false;
    var h = hexOf(S.elColor || "accent1");
    if (!h) return true;
    var n = parseInt(h.slice(1), 16), lum = (0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255;
    return lum > 0.55;
  }

  // ---------- Placing ----------
  function targetBox(S) {
    if (S.elPlace === "size") {
      var w = ST.evaluatePt(S.elW), h = String(S.elH || "").trim() ? ST.evaluatePt(S.elH) : null;
      if (w === null || !(w >= 36 && w <= 2000)) return { bad: "Width " + (ST.ptProblem(S.elW) || "must work out to 36 to 2000 points") + ". Try 3col, 8g or 240." };
      if (h !== null && !(h >= 18 && h <= 2000)) return { bad: "Height must work out to 18 to 2000 points, or stay empty to fit the text." };
      var g = ST.calculate();
      return { box: { x: g.left * PT, y: g.top * PT, w: w, h: h || 0 } };
    }
    return { fromSelection: true };
  }
  function place(saved) {
    var S = saved || {};
    if (!saved) Object.keys(defaults).forEach(function (key) { S[key] = ST.state[key]; });
    var t = targetBox(S);
    if (t.bad) { ST.toast(t.bad, true); return; }
    if (S.elKind === "fade") {
      var f1 = +S.elFdFrom, f2 = +S.elFdTo;
      if (!(f1 >= 0 && f1 <= 100 && f2 >= 0 && f2 <= 100)) { ST.toast("Solid until and Clear by are percentages from 0 to 100.", true); return; }
      if (!(f2 > f1)) { ST.toast("Clear by must be more than Solid until.", true); return; }
      if (S.elFdDir === "angle" && angleOf(S.elFdAng) === null) { ST.toast("Angle must be a number of degrees, such as 45.", true); return; }
      if (!fadeFile && !S._img && t.box) { ST.toast("Choose a picture first. Type a size places a new picture.", true); return; }
      if (fadeFile && !S._img) {
        var file = fadeFile;
        return ST._images.imageOf(file).then(function (im) { S._img = im; place(S); }, function () { ST.toast("Couldn't read that picture. Try a PNG or JPEG.", true); });
      }
    }
    if (!ST.needOffice()) return;
    if (!R.supported()) { ST.toast("Placing elements needs PowerPoint API 1.8.", true); return; }
    var kindName = (KINDS.filter(function (k) { return k.id === S.elKind; })[0] || KINDS[0]).name;
    ST.setRepeat("Place " + kindName, function () { place(S); });
    var placedName = null, replaced = false, missing = false, noPicture = false;
    if (!S.elKind || !BUILDERS[S.elKind]) { ST.toast("Pick an element first.", true); return; }
    ST.run(function (context) {
      var sel = context.presentation.getSelectedShapes();
      sel.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
      return context.sync().then(function () { return go(context, sel.items.slice()); });
    });
    function go(context, items) {
      if (t.fromSelection && !items.length) { ST.toast("Select a shape to replace, or choose Type a size and give a width.", true); return; }
      return ST.confirmSwap("place an element").then(function (ok) {
        if (!ok) return null;
        return R.edit(context, function (doc, extra) {
          var tree = doc.getElementsByTagNameNS(NS_P, "spTree")[0], box = t.box, old = null;
          if (t.fromSelection) {
            var s = items[0];
            old = R.matchShapes(doc, [{ left: s.left, top: s.top, width: s.width, height: s.height, name: s.name, id: s.id }], SHAPE_KINDS)[0];
            if (!old) { missing = true; return { count: 0 }; }
            box = { x: s.left, y: s.top, w: s.width, h: s.height };
          }
          var S2 = S;
          if (S.elKind === "fade") {
            S2 = Object.assign({}, S, { _dark: titleDark(S) });
            if (S._img) {
              var rId = extra.addImage(S._img.bytes, S._img.ext), h = box.h || box.w * S._img.h / S._img.w;
              S2._pic = { rId: rId, iw: S._img.w, ih: S._img.h, crop: ST._images.coverCrop(S._img.w, S._img.h, box.w, h, { x: 0.5, y: 0.5 }) };
              box = { x: box.x, y: box.y, w: box.w, h: h };
            } else if (old && old.localName === "pic") {
              S2._pic = { xml: new XMLSerializer().serializeToString(old) };
            } else { noPicture = true; return { count: 0 }; }
          }
          var built = elementXml(S.elKind, S2, box, S.elColor || "accent1", maxId(doc) + 1);
          var node = doc.importNode(new DOMParser().parseFromString(built.xml, "application/xml").documentElement, true);
          if (old) { old.parentNode.insertBefore(node, old); old.parentNode.removeChild(old); replaced = true; }
          else tree.appendChild(node);
          placedName = built.name;
          return { count: 1 };
        }).then(function (res) {
          if (!res || !res.count || !res.slideId || !ST.supports("1.5")) return res;
          var slide = context.presentation.slides.getItem(res.slideId), shapes = slide.shapes;
          shapes.load("items/id,items/name");
          return context.sync().then(function () {
            var hit = shapes.items.filter(function (x) { return x.name === placedName; })[0];
            if (hit) { slide.setSelectedShapes([hit.id]); return context.sync(); }
          }).catch(function () {}).then(function () { return res; });
        });
      }).then(function (res) {
        if (res === null) { ST.toast("Nothing was changed."); return; }
        if (missing) { ST.toast(R.missText(), true); return; }
        if (noPicture) { ST.toast("Choose a picture, or select one on the slide.", true); return; }
        if (!res || !res.count) { ST.toast("Couldn't place the element.", true); return; }
        ST.toast(S.elKind === "fade" ? (S._img ? "Placed an image fade. Use PowerPoint's Crop to adjust the picture." : "Added a fade and headline over the picture. Use PowerPoint's Crop to adjust it.")
          : (replaced ? "Replaced the shape with a " : "Placed a ") + kindName.toLowerCase() + ". Edit its text on the slide.");
        ST.refreshSelection();
      }, function (err) { ST.toast("Couldn't change the slide. " + (ST.errorText ? ST.errorText(err) : ""), true); });
    }
  }
  // Reads the theme colours once, from a copy of the slide that is never swapped
  var themeRead = false;
  function loadTheme() {
    if (themeRead || !ST.inOffice || !R.supported() || !(ST.isOpen && ST.isOpen("elements"))) return;
    themeRead = true;
    PowerPoint.run(function (context) {
      return R.edit(context, function (doc, extra) { themeHex = readTheme(extra && extra.files); return { count: 0 }; });
    }).catch(function () { themeRead = false; }).then(function () { renderColors(); renderKinds(); });
  }

  // ---------- Panel ----------
  function seg(id, opts) { return '<div class="seg seg' + opts.length + '" id="' + id + '">' + opts.map(function (o) { return '<button data-v="' + o[0] + '"' + (o[2] ? ' title="' + o[2] + '"' : "") + ">" + o[1] + "</button>"; }).join("") + "</div>"; }
  function field(id, label, ph, area) {
    return '<label class="field">' + label + (area ? '<textarea id="' + id + '" rows="3" placeholder="' + ph + '"></textarea>' : '<input type="text" id="' + id + '" placeholder="' + ph + '">') + "</label>";
  }
  var FIELDS = {
    stat: '<div class="el-fields" data-kind="stat">' + '<div class="row">' + field("elStTitle", "Title", "e.g. Region name") + field("elStValue", "Value", "e.g. +5.0%") + "</div>" +
      '<div class="toggle"><span class="label-row">Arrow from the sign' + ST.info("A value starting with + gets an up arrow, one starting with - gets a down arrow, and 0 gets a flat arrow.", "About the arrow") + '</span><label class="switch"><input type="checkbox" id="elStArrow"><span></span></label></div>' +
      field("elStSub", "Summary", "One line about the change") + field("elStBullets", "Bullets, one per line", "First point\nSecond point", true) +
      '<div class="row">' + field("elStFootB", "Footer figure", "e.g. 120 units") + field("elStFootN", "Footer note", "e.g. (15%)") + "</div></div>",
    pointer: '<div class="el-fields" data-kind="pointer">' + field("elPtTitle", "Title", "e.g. Key insight") + field("elPtBullets", "Bullets, one per line", "First point\nSecond point", true) +
      '<div class="row">' + field("elPtLabel", "Footer label", "e.g. Action needed:") + field("elPtFoot", "Footer text", "e.g. Next step") + "</div></div>",
    bignum: '<div class="el-fields" data-kind="bignum">' + field("elBnNum", "Number", "e.g. 75%") + field("elBnLabel", "Label", "What it measures") + field("elBnNote", "Note", "Optional") + "</div>",
    fade: '<div class="el-fields" data-kind="fade">' +
      '<div class="field"><span class="label-row">Picture' + ST.info("Choose a picture here, or leave it empty and select a picture on the slide: the fade and headline go over it.", "About the picture") + '</span>' +
      '<div class="pic-drop el-drop" id="elDrop" tabindex="0" role="button" aria-label="Paste or drop a picture for the image fade"><b>Click here and press Ctrl+V</b><span>or drop a picture, or <a href="#" id="elChoose">choose a file</a></span></div>' +
      '<input type="file" id="elFile" accept="image/*" hidden><div class="help" id="elPicInfo"></div></div>' +
      field("elFdTitle", "Headline", "Your headline here", true) +
      '<div class="field el-fadedir"><span class="label-row">Fade from' + ST.info("The side or corner where the colour is solid. A corner fades straight across to the opposite corner, whatever the picture's shape. Or type any angle: 0 is the top, 90 the right, turning clockwise.", "About fade from") + '</span>' +
      '<div class="el-compass" id="elFdDir" role="group" aria-label="Fade from">' + ["topleft", "top", "topright", "left", "", "right", "bottomleft", "bottom", "bottomright"].map(function (k) {
        return k ? '<button data-v="' + k + '" aria-label="' + COMPASS_NAMES[k] + '" title="' + COMPASS_NAMES[k] + '" aria-pressed="false"><svg viewBox="0 0 16 16" aria-hidden="true" style="transform:rotate(' + (COMPASS[k] + 180) + 'deg)"><path d="M8 3v10M4 9l4 4 4-4" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg></button>' : "<span></span>";
      }).join("") + '</div>' +
      '<label class="field el-angle"><span class="label-row">Angle (°)</span><input type="text" id="elFdAng" inputmode="numeric"></label><div class="help" id="elFdAngHelp"></div></div>' +
      '<div class="row"><label class="field"><span class="label-row">Solid until (%)' + ST.info("How far the colour stays solid before it starts to fade, from the side you picked.", "About solid until") + '</span><input type="text" id="elFdFrom" inputmode="numeric"></label>' +
      '<label class="field"><span class="label-row">Clear by (%)' + ST.info("Where the colour has faded to clear, so the picture shows fully from here.", "About clear by") + '</span><input type="text" id="elFdTo" inputmode="numeric"></label></div>' +
      '<div class="field">Headline colour' + seg("elFdText", [["auto", "Auto", "Dark on a light colour, white on a dark one"], ["dark", "Dark"], ["light", "White"]]) + '</div></div>'
  };
  var MARKUP =
    '<div class="el-kinds" id="elKinds"></div>' +
    '<div class="help" id="elKindTip"></div>' +
    '<div class="el-settings" id="elSettings">' +
    '<div class="field"><span class="label-row">Colour' + ST.info("<b>Theme</b> colours follow the theme. <b>Template</b> colours are the extra colours your template defines, and <b>Yours</b> are the colours saved in Colours. Headers use a darker shade of the colour you pick and lighter bands use tints of it.", "About colour") + '</span>' +
      '<div class="seg col-tabs el-col-tabs" id="elColTabs"><button data-v="theme">Theme</button><button data-v="template">Template</button><button data-v="mine">Yours</button></div>' +
      '<div class="el-colors" id="elColors"></div><div class="help" id="elColNote"></div></div>' +
    FIELDS.stat + FIELDS.pointer + FIELDS.bignum + FIELDS.fade +
    '<div class="group-label">Size and place</div>' +
    seg("elPlace", [["selection", "Replace shape", "Draw a shape, select it, and the element takes its size and place"], ["size", "Type a size", "A width in g, col or points, at the grid area's top left"]]) +
    '<div class="row el-size"><label class="field"><span class="label-row">Width' + ST.info("Points or formulas with the grid names: <code>3col</code>, <code>2col+gap</code>, <code>8g</code> or <code>240</code>.", "About width") + '</span><input type="text" id="elW" placeholder="e.g. 3col"></label>' +
      '<label class="field">Height<input type="text" id="elH" placeholder="Fits the text"></label></div>' +
    '<div class="help el-place-help" id="elPlaceHelp"></div>' +
    '<button class="btn primary" id="elPlaceBtn">Place element</button></div>';

  // A small drawing of each element, in the chosen colour, all the same size
  function icon(kind, hex) {
    var c = hex || "#4472C4", g = "#E9E9EC", t = "#9a9aa2";
    if (kind === "stat") return '<svg viewBox="0 0 60 72"><rect x="8" y="4" width="44" height="64" fill="#fff" stroke="' + c + '" stroke-width="1.6"/><rect x="8" y="4" width="44" height="16" fill="' + c + '"/><rect x="12" y="9" width="16" height="3" fill="#fff"/><rect x="38" y="9" width="10" height="3" fill="#fff"/><path d="M43 17l2-3 2 3z" fill="#fff"/><rect x="8" y="20" width="44" height="10" fill="' + c + '" fill-opacity="0.28"/><rect x="12" y="24" width="22" height="2" fill="' + t + '"/><rect x="8" y="30" width="44" height="1.6" fill="' + c + '"/><rect x="12" y="35" width="3" height="3" fill="' + c + '"/><rect x="18" y="35.5" width="26" height="2" fill="' + t + '"/><rect x="12" y="42" width="3" height="3" fill="' + c + '"/><rect x="18" y="42.5" width="20" height="2" fill="' + t + '"/><rect x="8" y="57" width="44" height="1.6" fill="' + c + '"/><rect x="12" y="61.5" width="14" height="2.4" fill="#555"/></svg>';
    if (kind === "pointer") return '<svg viewBox="0 0 60 72"><rect x="8" y="4" width="44" height="18" fill="' + c + '"/><rect x="8" y="4" width="44" height="18" fill="#000" fill-opacity="0.25"/><rect x="12" y="10" width="24" height="4" fill="#fff"/><rect x="8" y="22" width="44" height="30" fill="' + c + '"/><path d="M13 22h7l-3.5 4z" fill="' + c + '"/><path d="M13 22h7l-3.5 4z" fill="#000" fill-opacity="0.25"/><rect x="12" y="29" width="3" height="3" fill="#fff"/><rect x="18" y="29.5" width="24" height="2" fill="#fff"/><rect x="12" y="36" width="3" height="3" fill="#fff"/><rect x="18" y="36.5" width="18" height="2" fill="#fff"/><rect x="12" y="43" width="3" height="3" fill="#fff"/><rect x="18" y="43.5" width="22" height="2" fill="#fff"/><rect x="8" y="52" width="44" height="16" fill="' + c + '" fill-opacity="0.45"/><path d="M13 52h7l-3.5 4z" fill="' + c + '"/><rect x="12" y="58" width="12" height="1.8" fill="#555"/><rect x="12" y="62" width="22" height="3" fill="#222"/></svg>';
    if (kind === "fade") return '<svg viewBox="0 0 60 72"><defs><linearGradient id="elFadeIco" x1="0" y1="0" x2="0" y2="1"><stop offset="0.2" stop-color="' + c + '"/><stop offset="0.7" stop-color="' + c + '" stop-opacity="0"/></linearGradient></defs><rect x="8" y="4" width="44" height="64" fill="#9aa7b4"/><path d="M8 68 L24 44 L34 54 L44 40 L52 50 V68 Z" fill="#6f7d8c"/><circle cx="40" cy="30" r="5" fill="#c9d2db"/><rect x="8" y="4" width="44" height="64" fill="url(#elFadeIco)"/><rect x="13" y="10" width="26" height="4" fill="#1B2430"/><rect x="13" y="17" width="20" height="4" fill="#1B2430"/></svg>';
    return '<svg viewBox="0 0 60 72"><rect x="10" y="16" width="3" height="40" fill="' + c + '"/><text x="18" y="38" font-family="Segoe UI, Arial, sans-serif" font-weight="700" font-size="20" fill="' + c + '">75%</text><rect x="18" y="44" width="26" height="3" fill="#333"/><rect x="18" y="50" width="32" height="2" fill="' + t + '"/></svg>';
  }
  function renderKinds() {
    var box = $("elKinds"), hex = /^#/.test(ST.state.elColor) ? ST.state.elColor : themeHex[ST.state.elColor];
    box.innerHTML = "";
    KINDS.forEach(function (k) {
      var b = document.createElement("button");
      b.className = "el-tile" + (ST.state.elKind === k.id ? " on" : "");
      b.title = k.tip; b.setAttribute("data-kind", k.id); b.setAttribute("aria-pressed", String(ST.state.elKind === k.id));
      b.innerHTML = '<span class="el-icon">' + icon(k.id, hex) + '</span><span class="el-name"></span>';
      b.querySelector(".el-name").textContent = k.name;
      b.addEventListener("click", function () { ST.state.elKind = k.id; ST.save(); render(); });
      box.appendChild(b);
    });
    var cur = KINDS.filter(function (k) { return k.id === ST.state.elKind; })[0];
    $("elKindTip").textContent = cur ? cur.tip : "Pick an element to see its settings.";
    $("elSettings").hidden = !cur;
    Array.prototype.forEach.call(document.querySelectorAll(".el-fields"), function (f) { f.hidden = !cur || f.getAttribute("data-kind") !== cur.id; });
  }
  // Colours: theme colours (which follow the theme), then the template's own colours and yours,
  // the same lists the Colours tool shows. Template and your colours are fixed colours.
  function colourLists() {
    var C = ST._colours || {}, tpl = C.template ? C.template() : [], mine = C.get ? C.get() : [];
    return {
      theme: COLORS.map(function (c) { return { v: c[0], name: c[1], hex: c[0].charAt(0) === "#" ? c[0] : themeHex[c[0]] }; }),
      template: tpl.filter(function (c) { return c && c.hex && c.hex !== "#FFFFFF"; }).map(function (c) { return { v: c.hex, name: c.name || c.hex, hex: c.hex }; }),
      mine: mine.filter(function (c) { return c && c.hex; }).map(function (c) { return { v: c.hex, name: c.name || c.hex, hex: c.hex }; })
    };
  }
  function renderColors() {
    var box = $("elColors"), tabs = $("elColTabs");
    if (!box) return;
    var L = colourLists(), have = { theme: true, template: L.template.length > 0, mine: L.mine.length > 0 };
    var cur = ST.state.elColor || "accent1", inTab = function (k) { return L[k].some(function (c) { return c.v === cur; }); };
    var tab = have[ST.state.elColTab] ? ST.state.elColTab : (inTab("template") ? "template" : inTab("mine") ? "mine" : "theme");
    Array.prototype.forEach.call(tabs.children, function (b) { var v = b.getAttribute("data-v"); b.hidden = !have[v]; b.classList.toggle("on", v === tab); });
    tabs.hidden = !have.template && !have.mine;
    tabs.style.gridTemplateColumns = "repeat(" + Object.keys(have).filter(function (k) { return have[k]; }).length + ", 1fr)";
    box.innerHTML = "";
    L[tab].forEach(function (c) {
      var b = document.createElement("button");
      b.className = "el-color" + (cur === c.v ? " on" : "");
      b.title = c.name + (c.hex && c.name !== c.hex ? " " + c.hex : ""); b.setAttribute("aria-label", c.name); b.setAttribute("data-slot", c.v);
      b.innerHTML = '<span style="background:' + (c.hex || "var(--field-line)") + '"></span>';
      b.addEventListener("click", function () { ST.state.elColor = c.v; ST.state.elColTab = tab; ST.save(); renderColors(); renderKinds(); });
      box.appendChild(b);
    });
    var note = $("elColNote"), chosen = L.theme.concat(L.template, L.mine).filter(function (c) { return c.v === cur; })[0];
    note.textContent = /^#/.test(cur) ? (chosen ? chosen.name + ", " : "") + cur + ". A fixed colour: it stays the same if the theme changes." : "A theme colour: the element follows the theme.";
  }
  function renderPlace() {
    var size = ST.state.elPlace === "size";
    Array.prototype.forEach.call($("elPlace").children, function (b) { b.classList.toggle("on", b.getAttribute("data-v") === ST.state.elPlace); });
    document.querySelector(".el-size").hidden = !size;
    var help = $("elPlaceHelp");
    if (!size) { help.textContent = "Draw a shape where the element should go, select it, then click Place element."; help.classList.remove("bad"); return; }
    var r = targetBox(ST.state);
    help.textContent = r.bad ? r.bad : "Width " + ST.nice(r.box.w / PT) + " in (" + ST.gText(r.box.w / PT) + ")" + (r.box.h ? ", height " + ST.nice(r.box.h / PT) + " in" : ", height fits the text") + ", at the grid area's top left.";
    help.classList.toggle("bad", !!r.bad);
  }
  function renderFade() {
    Array.prototype.forEach.call($("elFdText").children, function (b) { b.classList.toggle("on", b.getAttribute("data-v") === ST.state.elFdText); });
    var fa = fadeAngle(ST.state), typed = ST.state.elFdDir === "angle", bad = typed && angleOf(ST.state.elFdAng) === null;
    Array.prototype.forEach.call($("elFdDir").querySelectorAll("button"), function (b) {
      var hit = b.getAttribute("data-v") === fa.point && !bad;
      b.classList.toggle("on", hit && !typed); b.classList.toggle("near", hit && typed); b.setAttribute("aria-pressed", hit && !typed ? "true" : "false");
    });
    var ang = $("elFdAng"); if (document.activeElement !== ang) ang.value = typed ? ST.state.elFdAng : String(fa.deg);
    var h = $("elFdAngHelp");
    h.textContent = bad ? "Angle must be a number of degrees, such as 45." : typed ? "A true " + fa.deg + "° angle. The headline goes near the " + COMPASS_NAMES[fa.point].toLowerCase() + "." : fa.scaled ? "Corner to corner, solid at the " + COMPASS_NAMES[fa.point].toLowerCase() + "." : "Solid at the " + COMPASS_NAMES[fa.point].toLowerCase() + ".";
    h.classList.toggle("bad", bad); ang.classList.toggle("bad", bad);
    $("elPicInfo").textContent = fadeFile ? "Picture: " + (fadeFile.name || "pasted picture") + ", " + Math.max(1, Math.round(fadeFile.size / 1024)) + " KB. Placed at full resolution." : "No picture chosen. The selected picture on the slide is used.";
  }
  function setFadeFile(file) {
    if (!file || !/^image\//.test(file.type || "")) { ST.toast("That isn't a picture. Choose a PNG, JPEG, GIF or BMP.", true); return; }
    fadeFile = file; renderFade();
  }
  function render() { renderKinds(); renderColors(); renderPlace(); renderFade(); $("elStArrow").checked = ST.state.elStArrow !== false; }
  function build(body) {
    body.appendChild(ST.html(MARKUP));
    ["elStTitle", "elStValue", "elStSub", "elStBullets", "elStFootB", "elStFootN", "elPtTitle", "elPtBullets", "elPtLabel", "elPtFoot", "elBnNum", "elBnLabel", "elBnNote", "elFdTitle", "elFdFrom", "elFdTo", "elW", "elH"].forEach(function (k) {
      ST.bindField($(k), k, k === "elW" || k === "elH" ? { onInput: renderPlace } : null);
    });
    $("elStArrow").addEventListener("change", function () { ST.state.elStArrow = $("elStArrow").checked; ST.save(); });
    Array.prototype.forEach.call($("elPlace").children, function (b) {
      b.addEventListener("click", function (ev) { ev.preventDefault(); ST.state.elPlace = b.getAttribute("data-v"); ST.save(); renderPlace(); });
    });
    Array.prototype.forEach.call($("elColTabs").children, function (b) {
      b.addEventListener("click", function (ev) { ev.preventDefault(); ST.state.elColTab = b.getAttribute("data-v"); ST.save(); renderColors(); });
    });
    Array.prototype.forEach.call($("elFdText").children, function (b) {
      b.addEventListener("click", function (ev) { ev.preventDefault(); ST.state.elFdText = b.getAttribute("data-v"); ST.save(); renderFade(); });
    });
    Array.prototype.forEach.call($("elFdDir").querySelectorAll("button"), function (b) {
      b.addEventListener("click", function (ev) { ev.preventDefault(); var k = b.getAttribute("data-v"); ST.state.elFdDir = k; ST.state.elFdAng = String(COMPASS[k]); ST.save(); renderFade(); });
    });
    $("elFdAng").addEventListener("input", function () { ST.state.elFdAng = $("elFdAng").value; ST.state.elFdDir = "angle"; ST.saveSoon(); renderFade(); });
    var drop = $("elDrop"), input = $("elFile");
    drop.addEventListener("paste", function (ev) {
      var items = (ev.clipboardData && ev.clipboardData.items) || [], file = null;
      for (var i = 0; i < items.length && !file; i++) if (items[i].kind === "file" && /^image\//.test(items[i].type)) file = items[i].getAsFile();
      ev.preventDefault();
      if (file) setFadeFile(file); else ST.toast("The clipboard has no picture. Copy a picture, then press Ctrl+V here.", true);
    });
    drop.addEventListener("click", function (ev) { if (ev.target.id !== "elChoose") drop.focus(); });
    drop.addEventListener("dragover", function (ev) { ev.preventDefault(); drop.classList.add("over"); });
    drop.addEventListener("dragleave", function () { drop.classList.remove("over"); });
    drop.addEventListener("drop", function (ev) { ev.preventDefault(); drop.classList.remove("over"); var fl = ev.dataTransfer && ev.dataTransfer.files; if (fl && fl[0]) setFadeFile(fl[0]); });
    $("elChoose").addEventListener("click", function (ev) { ev.preventDefault(); input.click(); });
    input.addEventListener("change", function () { if (input.files[0]) setFadeFile(input.files[0]); input.value = ""; });
    $("elPlaceBtn").addEventListener("click", function () { place(null); });
    render();
    ST.on("reset", render);
    ST.on("change", renderPlace, "elements");
    ST.on("layout", function () { loadTheme(); renderColors(); }, "elements");
    ST.on("colours", function () { renderColors(); renderKinds(); });
    ST.on("ready", function () { loadTheme(); if (ST._colours) ST._colours.ensure(); });
  }

  ST.registerTool({
    id: "elements",
    title: "Elements",
    icon: ICON,
    levels: [1],
    defaultLevel: 1,
    defaults: defaults,
    tip: { what: "Drops in prebuilt design elements in your theme colours: stat cards, pointer cards, big numbers and image fades.", steps: ["Pick an element and fill in its text.", "Draw a shape where it should go and select it, or type a width.", "Click Place element, then edit the text on the slide."] },
    build: build
  });

  ST._elements = { fadeFill: fadeFill, fadeAngle: fadeAngle, titleDark: titleDark, setFadeFile: setFadeFile, elementXml: elementXml, arrowFor: arrowFor, bullets: bullets, readTheme: readTheme, targetBox: targetBox, place: place, KINDS: KINDS };
})();
