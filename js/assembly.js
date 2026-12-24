/* Assembly drawings (ST.assembly): wall, floor and roof sections and plans drawn as SVG in the style of the
   ROCKWOOL detail sets (3" = 1'-0", AutoCAD hatches, measured line weights), with leaders or numbered callouts.
   The builder dialog and the Assembly tool both draw with it. Materials come from ST.assemblyLib. */
(function () {
  "use strict";

  var ST = window.ST;
  var mat = function (id) {
    return ST.assemblyLib.M[id];
  };
  var S18 = 18; // points per real inch: the details are drawn at 3" = 1'-0"
  var W = {
    heavy: 0.84,
    lead: 0.54,
    sym: 0.3,
    fine: 0.24,
    brk: 2.2
  }; // line weights measured from the PDFs; break lines from the Illustrator details
  // Fills: the PDF look (insulation tinted, everything else white), or the colours of the Illustrator details (st.colour)
  var PDF = { batt: "#E1E3C6", board: "#E1E3C6", wood: "#fff", ply: "", clad: "#fff" };
  var COLOUR = { batt: "#DDDDC1", board: "#BCBC83", wood: "#E6CC8D", ply: "#E6CC8D", clad: "#6E6257" };
  var C = PDF;
  var FONT = "Arial, 'Liberation Sans', Helvetica, sans-serif",
    FS = 9.43,
    LEAD = 10.8;
  var GRAVEL = {
    p: 44.548,
    d: "M30.42,10.89 L30.66,15.15 M8.16,33.15 L8.34,37.41 M30.66,15.15 L25.98,20.67 M8.34,37.41 L3.66,42.99 M3.66,42.99 L-1.44,42.75 M48.24,42.99 L43.08,42.75 M25.98,20.67 L20.82,20.49 M45.12,12.69 L49.56,17.55 M22.86,34.95 L27.3,39.87 M0.54,12.69 L5.04,17.55 M5.04,17.55 L11.04,20.01 M27.3,39.87 L33.3,42.27 M11.04,20.01 L15.96,15.57 M33.3,42.27 L38.22,37.83 M15.96,15.57 L17.04,6.87 M38.22,37.83 L39.3,29.13 M17.04,51.45 L13.26,44.07 M17.04,6.87 L13.26,-0.45 M39.3,29.13 L35.52,21.81 M13.26,44.07 L6.78,42.51 M35.52,21.81 L29.1,20.25 M13.26,-0.45 L6.78,-2.01 M6.78,42.51 L1.02,47.43 M29.1,20.25 L23.28,25.17 M51.36,-2.01 L45.54,2.85 M6.78,-2.01 L1.02,2.85 M45.54,2.85 L45.12,12.69 M23.28,25.17 L22.86,34.95 M1.02,2.85 L0.54,12.69 M22.86,35.37 L19.5,35.61 M45.12,13.11 L41.76,13.35 M0.54,13.11 L-2.76,13.35 M19.5,35.61 L14.4,39.39 M41.76,13.35 L36.66,17.13 M36.66,17.13 L36.66,21.57 M14.4,-5.13 L14.4,-0.69 M14.4,39.39 L14.4,43.83 M32.4,15.99 L31.5,18.27 M10.14,38.31 L9.24,40.53 M31.5,18.27 L34.62,19.59 M9.24,40.53 L12.36,41.85 M12.36,41.85 L13.68,36.51 M34.62,19.59 L36,14.25 M13.68,36.51 L10.14,38.31 M36,14.25 L32.4,15.99 M18.6,31.17 L21.3,26.25 M40.86,8.91 L43.56,3.99 M21.3,26.25 L19.26,22.05 M43.56,48.51 L41.52,44.31 M43.56,3.99 L41.52,-0.27 M31.5,9.75 L36,11.55 M9.24,32.07 L13.68,33.81 M36,11.55 L40.86,8.91 M13.68,33.81 L18.6,31.17 M32.4,0.45 L37.32,-1.83 M10.14,22.71 L15.06,20.49 M32.4,44.97 L37.32,42.75 M37.32,-1.83 L41.52,-0.27 M15.06,20.49 L19.26,22.05 M37.32,42.75 L41.52,44.31 M9.48,31.83 L7.68,27.39 M31.74,9.57 L29.94,5.07 M7.68,27.39 L10.14,22.71 M29.94,5.07 L32.4,0.45 M29.94,49.65 L32.4,44.97 M20.82,20.49 L19.74,18.03 M43.08,42.75 L42,40.29 M8.16,33.15 L6.78,32.25 M30.42,10.89 L29.1,9.99 M6.78,32.25 L1.26,35.61 M29.1,9.99 L23.52,13.35 M45.78,35.61 L42,40.29 M23.52,13.35 L19.74,18.03 M1.26,35.61 L-2.58,40.29 M14.4,-0.69 L18.84,0.21 M36.66,21.57 L41.1,22.47 M14.4,43.83 L18.84,44.73 M18.84,0.21 L25.08,-4.71 M-3.42,22.47 L2.82,17.55 M41.1,22.47 L47.34,17.55 M18.84,44.73 L25.08,39.87 M2.82,17.55 L1.92,14.43 M25.08,39.87 L24.18,36.75 M24.18,36.75 L22.86,35.37 M1.92,14.43 L0.54,13.11 M46.44,14.43 L45.12,13.11 M0.12,35.37 L-4.14,34.29 M44.64,35.37 L40.44,34.29 M22.38,13.11 L18.18,12.03 M18.18,12.03 L17.7,3.51 M40.44,34.29 L39.96,25.83 M-4.56,25.83 L1.26,20.01 M17.7,3.51 L23.52,-2.25 M17.7,48.09 L23.52,42.27 M39.96,25.83 L45.78,20.01 M1.26,20.01 L6.12,19.11 M23.52,42.27 L28.38,41.43 M28.38,-3.15 L30.66,0.87 M28.38,41.43 L30.66,45.39 M6.12,19.11 L8.34,23.13 M30.66,45.39 L28.38,52.53 M30.66,0.87 L28.38,8.01 M8.34,23.13 L6.12,30.27 M50.7,30.27 L44.64,35.37 M6.12,30.27 L0.12,35.37 M28.38,8.01 L22.38,13.11"
  };
  var CONC = {
    p: 150,
    d: "M54.2,24.58 L59.84,17.86 M70.4,112.54 L76.04,105.82 M138.08,31.9 L143.72,25.18 M54.2,24.58 L61.16,25.18 M138.08,31.9 L145.1,32.5 M70.4,112.54 L77.42,113.2 M77.42,113.2 L76.04,105.82 M61.16,25.18 L59.84,17.86 M145.1,32.5 L143.72,25.18 M5.66,19.96 L14.78,10.48 M25.94,148.3 L30.32,143.8 M130.52,39.34 L139.64,29.8 M30.8,148.3 L30.32,143.8 M16.1,21.58 L14.78,10.48 M140.96,40.96 L139.64,29.8 M5.66,19.96 L16.1,21.58 M130.52,39.34 L140.96,40.96 M30.92,41.38 L39.14,38.26 M129.26,3.64 L137.42,0.52 M2.48,126.22 L10.64,123.1 M100.76,88.48 L108.98,85.36 M129.26,3.64 L135.08,7.6 M30.92,41.38 L36.74,45.34 M100.76,88.48 L106.58,92.44 M2.48,126.22 L8.3,130.18 L10.64,123.1 M36.74,45.34 L39.14,38.26 M106.58,92.44 L108.98,85.36 M135.08,7.6 L137.42,0.52 M57.68,23.74 L57.68,23.74 M56.24,62.68 L56.24,62.68 M117.74,15.52 L117.74,15.52 M54.8,101.68 L54.8,101.68 M116.3,54.46 L116.3,54.46 M53.42,140.62 L53.42,140.62 M114.92,93.4 L114.92,93.4 M113.48,132.34 L113.48,132.34 M44.78,34 L44.78,34 M74.12,30.16 L74.12,30.16 M118.4,24.34 L118.4,24.34 M14,80.14 L14,80.14 M43.34,76.3 L43.34,76.3 M87.62,70.48 L87.62,70.48 M12.56,122.44 L12.56,122.44 M56.84,116.62 L56.84,116.62 M130.76,106.9 L130.76,106.9 M148.4,14.26 L148.4,14.26 M85.94,11.62 L85.94,11.62 M110.6,27.34 L110.6,27.34 M23.48,8.98 L23.48,8.98 M48.14,24.7 L48.14,24.7 M125.12,73.72 L125.12,73.72 M62.66,71.08 L62.66,71.08 M0.2,68.44 L0.2,68.44 M102.32,133.54 L102.32,133.54 M39.86,130.9 L39.86,130.9 M64.52,146.62 L64.52,146.62 M2.06,143.98 L2.06,143.98 M97.58,54.46 L97.58,54.46 M125.66,80.14 L125.66,80.14 M29.36,66.16 L29.36,66.16 M57.38,91.84 L57.38,91.84 M102.08,132.82 L102.08,132.82 M33.86,144.52 L33.86,144.52"
  };

  // ---------- Hatches, as AutoCAD would draw them, in drawing points ----------
  function sandPath(n, size, seed) {
    var s = seed,
      d = "";
    var r = function () {
      return (s = (s * 9301 + 49297) % 233280) / 233280;
    };
    for (var i = 0; i < n; i++) d += "M" + (r() * size).toFixed(2) + "," + (r() * size).toFixed(2) + "h0";
    return d;
  }
  var SAND = sandPath(380, 40, 7);
  var DOTS = sandPath(130, 40, 11); // sparse stipple: generic sheathing and non-combustible decks
  var MORTAR = sandPath(120, 24, 5); // dense stipple in mortar joints
  function plyTile() {
    var d = "";
    for (var j = 0; j < 12; j++) {
      var y = j * 2.25;
      d += "M0," + y + "H27";
      var x = 11.25 * j % 27;
      d += "M" + x + "," + (y + 2.25) + "l2.25,-2.25";
      if (x > 24.75) d += "M" + (x - 27) + "," + (y + 2.25) + "l2.25,-2.25";
    }
    return d;
  }
  var PLY = plyTile();
  var defs = function (rot) {
    return '\n<pattern id="h31" width="10" height="6.75" patternUnits="userSpaceOnUse" patternTransform="rotate(' + (-45 + rot) + ')"><path d="M0,3.375H10" stroke="#000" stroke-width="' + W.sym + '"/></pattern>\n<pattern id="h31g" width="10" height="2.93" patternUnits="userSpaceOnUse" patternTransform="rotate(' + (-45 + rot) + ')"><path d="M0,1.465H10" stroke="#000" stroke-width="' + W.sym + '"/></pattern>\n<pattern id="h33" width="13.5" height="18" patternUnits="userSpaceOnUse" patternTransform="rotate(' + (-45 + rot) + ')"><path d="M0,4.5H13.5M0,13.5H9" stroke="#000" stroke-width="' + W.sym + '"/></pattern>\n<pattern id="hbr" width="10" height="8.99" patternUnits="userSpaceOnUse" patternTransform="rotate(' + (-45 + rot) + ')"><path d="M0,4.5H10" stroke="#000" stroke-width="' + W.sym + '"/></pattern>\n<pattern id="hsand" width="40" height="40" patternUnits="userSpaceOnUse"><path d="' + SAND + '" stroke="#000" stroke-width="0.35" stroke-linecap="round"/></pattern>\n<pattern id="hgrav" width="' + GRAVEL.p + '" height="' + GRAVEL.p + '" patternUnits="userSpaceOnUse"><path d="' + GRAVEL.d + '" stroke="#000" stroke-width="0.14" fill="none"/></pattern>\n<pattern id="hgrid" width="2.9" height="2.9" patternUnits="userSpaceOnUse"><circle cx="1.45" cy="1.45" r="0.2" fill="#000"/></pattern>\n<pattern id="hgridf" width="1.44" height="1.44" patternUnits="userSpaceOnUse"><circle cx="0.72" cy="0.72" r="0.2" fill="#555"/></pattern>\n<pattern id="hdots" width="40" height="40" patternUnits="userSpaceOnUse"><path d="' + DOTS + '" stroke="#000" stroke-width="0.35" stroke-linecap="round"/></pattern>\n<pattern id="hmortar" width="24" height="24" patternUnits="userSpaceOnUse"><path d="' + MORTAR + '" stroke="#000" stroke-width="0.35" stroke-linecap="round"/></pattern>\n<pattern id="hconc" width="' + CONC.p + '" height="' + CONC.p + '" patternUnits="userSpaceOnUse" patternTransform="scale(0.5)"><path d="' + CONC.d + '" stroke="#000" stroke-width="' + W.sym * 2 + '" stroke-linecap="round" stroke-linejoin="round" fill="none"/></pattern>';
  };
  // Plywood plies follow the layer, so each layer gets its own copy placed on its face
  var plyDef = function (id, x, y, deg) {
    return '<pattern id="' + id + '" width="27" height="27" patternUnits="userSpaceOnUse" patternTransform="translate(' + x.toFixed(2) + "," + y.toFixed(2) + ") rotate(" + (deg || 0).toFixed(3) + ')"><path d="' + PLY + '" stroke="#000" stroke-width="' + W.fine + '" fill="none"/></pattern>';
  };

  // ---------- Lengths, written the way the details write them ----------
  var FR = {
    "1/2": "½",
    "1/4": "¼",
    "3/4": "¾",
    "1/8": "⅛",
    "3/8": "⅜",
    "5/8": "⅝",
    "7/8": "⅞"
  };
  function inch(v) {
    var n = Math.round(v * 16),
      w = Math.floor(n / 16);
    var r = n % 16,
      d = 16;
    while (r && r % 2 === 0) {
      r /= 2;
      d /= 2;
    }
    var fr = r ? r + "/" + d : "",
      g = FR[fr];
    return (w ? String(w) : "") + (fr ? g || (w ? " " : "") + fr : w ? "" : "0") + '"';
  }
  var mm = function (v) {
    return Math.round(v * 25.4) + "mm";
  };
  // Units for labels, set by each drawing: both (imperial with metric), in or mm
  var units = "both";
  // Callout text: the template's body font where the drawing is placed (st.font), else Arial as in the PDFs
  var textFace = FONT;
  var size = function (v) {
    return units === "in" ? inch(v) : units === "mm" ? mm(v) : inch(v) + " (" + mm(v) + ")";
  };
  function parseLen(s) {
    s = String(s || "").trim().toLowerCase();
    var m = s.match(/^([\d.]+)\s*mm$/);
    if (m) return +m[1] / 25.4;
    // Inch marks and words go, so 1 5/8, 1-5/8, 1"-5/8", 1 5/8 in and 1.625 all read as 1.625
    s = s.replace(/inches|inch|in\b/g, " ").replace(/["”″“]/g, " ").replace(/[½¼¾⅛⅜⅝⅞]/g, function (c) {
      return " " + {
        "½": "1/2",
        "¼": "1/4",
        "¾": "3/4",
        "⅛": "1/8",
        "⅜": "3/8",
        "⅝": "5/8",
        "⅞": "7/8"
      }[c];
    }).replace(/\s*\/\s*/g, "/").replace(/(\d)\s*-\s*(?=\d)/g, "$1 ").trim();
    if (!s) return null;
    var t = 0;
    for (var _i2 = 0, _s$split2 = s.split(/\s+/); _i2 < _s$split2.length; _i2++) {
      var p = _s$split2[_i2];
      var _f = p.split("/");
      var v = _f.length === 2 ? +_f[0] / +_f[1] : +p;
      if (!isFinite(v)) return null;
      t += v;
    }
    return t;
  }
  var labelOf = function (l) {
    var m = mat(l.m),
      pre = l.pre !== undefined ? l.pre : m.pre || "";
    // lt names the product size when the drawn layer differs (a 9½" batt filling a 9¼" cavity)
    return (l.tl !== undefined ? l.tl : m.tl) ? pre + size(l.lt || l.t) + " " + l.text : l.text;
  };
  var esc = ST.esc;
  var cv = document.createElement("canvas").getContext("2d");
  var tw = function (t, sz) {
    cv.font = sz + "px " + textFace;
    return cv.measureText(t).width;
  };
  function wrap(t, max, sz) {
    var out = [];
    var line = "";
    for (var _i4 = 0, _t$split2 = t.split(" "); _i4 < _t$split2.length; _i4++) {
      var w = _t$split2[_i4];
      var c = line ? line + " " + w : w;
      if (tw(c, sz || FS) > max && line) {
        out.push(line);
        line = w;
      } else line = c;
    }
    if (line) out.push(line);
    return out;
  }
  var f = function (n) {
    return (Math.round(n * 100) / 100).toString();
  };

  // ---------- One layer's symbol, in its own u (through the wall) and v (along it) ----------
  // P maps (u, v) to the sheet. Layers are axis aligned before a roof turns, so rectangles stay rectangles.
  function layerSvg(l, u0, w, Lv, P, ctx) {
    var m = mat(l.m),
      k = m.k,
      o = [];
    var rect = function (a, b, c, d, attr) {
      var q = [P(a, c), P(b, c), P(b, d), P(a, d)];
      return '<path d="M' + q.map(function (p) {
        return f(p[0]) + "," + f(p[1]);
      }).join("L") + 'Z" ' + attr + "/>";
    };
    var path = function (pts, attr) {
      return '<path d="' + pts.map(function (p, i) {
        return (i ? "L" : "M") + f(P(p[0], p[1])[0]) + "," + f(P(p[0], p[1])[1]);
      }).join("") + '" ' + attr + "/>";
    };
    var line = function (a, c, b, d, wt, dash) {
      return path([[a, c], [b, d]], 'fill="none" stroke="#000" stroke-width="' + wt + '"' + (dash ? ' stroke-dasharray="' + dash + '" stroke-linecap="' + (/^0 /.test(dash) || dash.includes(" 0 ") ? "round" : "butt") + '"' : ""));
    };
    // A screw from its head (h) to its tip (t), both [u, v]: the shank with a short head across it
    var screw = function (h, t) {
      if (!ctx.fast) return "";
      var a = P(h[0], h[1]), b = P(t[0], t[1]), dx = b[0] - a[0], dy = b[1] - a[1], L = Math.hypot(dx, dy) || 1, hw = 0.2 * S18;
      var nx = -dy / L * hw, ny = dx / L * hw;
      return '<path d="M' + f(a[0]) + "," + f(a[1]) + "L" + f(b[0]) + "," + f(b[1]) + "M" + f(a[0] + nx) + "," + f(a[1] + ny) + "L" + f(a[0] - nx) + "," + f(a[1] - ny) + '" fill="none" stroke="#000" stroke-width="' + W.heavy + '"/>';
    };
    var clip = ctx.id + "c";
    var inClip = function (s) {
      return '<g clip-path="url(#' + clip + ')">' + s + "</g>";
    };
    ctx.defs.push('<clipPath id="' + clip + '">' + rect(u0, u0 + w, 0, Lv, "") + "</clipPath>");
    if (k === "board" || k === "cavity" || k === "batt" && !/^optional/i.test(l.text || "") || k === "foam") o.push(rect(u0, u0 + w, 0, Lv, 'fill="' + (k === "foam" ? "#fff" : k === "batt" ? C.batt : C.board) + '"'));
    if (k === "ply" && C.ply) o.push(rect(u0, u0 + w, 0, Lv, 'fill="' + C.ply + '"'));
    if (k === "board") {
      // Rigid board: one zigzag at 45 degrees from face to face
      var pts = [];
      for (var v = -w, i = 0; v <= Lv + w; v += w, i++) pts.push([i % 2 ? u0 + w : u0, v]);
      o.push(inClip(path(pts, 'fill="none" stroke="#000" stroke-width="' + W.sym + '" stroke-linejoin="miter"')));
    }
    if (k === "cavity") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#h33)"'));
    if (k === "foam") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#h31)"'));
    if (k === "egyp") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#h31g)"'));
    if (k === "batt" || k === "joist" && l.fill !== "" && (l.fill || m.fill)) {
      if (k === "joist" && !ctx.roof) o.push(rect(u0, u0 + w, 0, Lv, 'fill="' + C.batt + '"'));
      // Batt: touching half circles on both faces, a zigzag between their joints. Loop size is a quarter of the depth, as measured in every detail.
      var D = w / 4,
        r = D / 2,
        a = u0 + r,
        b = u0 + w - r;
      var d = "";
      // In plan the loops fill each bay between studs or joists from face to face: the loop length is stretched a
      // little so a whole number of loops fits the bay, and the offset loops on the far face are cut at the framing
      var loops = function (s0, s1, DD) {
        var rr = DD / 2,
          rx = ctx.vertical ? r : rr,
          ry = ctx.vertical ? rr : r;
        for (var _v = s0 - DD; _v < s1 + DD; _v += DD) {
          var p0 = P(a, _v),
            p1 = P(a, _v + DD),
            q0 = P(b, _v + rr),
            q1 = P(b, _v + rr + DD);
          d += "M" + f(p0[0]) + "," + f(p0[1]) + "A" + f(rx) + "," + f(ry) + " 0 0 " + ctx.sweep + " " + f(p1[0]) + "," + f(p1[1]);
          d += "M" + f(q0[0]) + "," + f(q0[1]) + "A" + f(rx) + "," + f(ry) + " 0 0 " + (1 - ctx.sweep) + " " + f(q1[0]) + "," + f(q1[1]);
          d += "M" + f(p0[0]) + "," + f(p0[1]) + "L" + f(q0[0]) + "," + f(q0[1]) + "L" + f(p1[0]) + "," + f(p1[1]);
        }
      };
      if (ctx.bays) {
        ctx.bays.forEach(function (_ref, j) {
          var s0 = _ref[0],
            s1 = _ref[1];
          var len = s1 - s0;
          if (len <= 0) return;
          var n = Math.max(1, Math.round(len / D)),
            id = clip + "b" + j;
          ctx.defs.push('<clipPath id="' + id + '">' + rect(u0, u0 + w, Math.max(0, s0), Math.min(Lv, s1), "") + "</clipPath>");
          d = "";
          loops(s0, s1, len / n);
          o.push('<g clip-path="url(#' + id + ')"><path d="' + d + '" fill="none" stroke="#000" stroke-width="' + W.sym + '"/></g>');
        });
        d = "";
      } else loops(-D, Lv + D, D);
      o.push(inClip('<path d="' + d + '" fill="none" stroke="#000" stroke-width="' + W.sym + '"' + (/^optional/i.test(l.text || "") ? ' stroke-dasharray="4.1 2.4"' : "") + "/>"));
    }
    if (k === "joist" && !ctx.roof) {
      var face = 1.5 * S18,
        sp = (l.sp || m.sp || 16) * S18;
      // As many joists as fit, centred, so the cut ends show the same space on both sides
      for (var _v2 = joistStart(Lv, sp, face); _v2 < Lv - face / 2; _v2 += sp) {
        o.push(rect(u0, u0 + w, _v2 - face / 2, _v2 + face / 2, 'fill="' + C.wood + '" stroke="#000" stroke-width="' + W.heavy + '"'));
        o.push(line(u0, _v2 - face / 2, u0 + w, _v2 + face / 2, W.sym) + line(u0, _v2 + face / 2, u0 + w, _v2 - face / 2, W.sym));
      }
    }
    if (k === "rc") {
      // Resilient channel (RC-1): a ½" deep steel channel across the framing. Its mounting flange is screwed to each
      // stud or joist and the board is screwed to its face, so the board never touches the framing. Cut across, as in a
      // section along the studs, it shows its profile at its spacing; in plan it runs along the cut as a continuous strip.
      var dir = ctx.flip ? 1 : -1,
        us = ctx.flip ? u0 : u0 + w,
        uf = us + dir * w,
        rq = S18,
        bold = W.heavy * 1.3;
      var at = function (du, v) {
        return [us + dir * du, v];
      };
      if (ctx.plan || ctx.studs) {
        o.push(line(uf, 0, uf, Lv, bold) + line(us + dir * 0.06 * rq, 0, us + dir * 0.06 * rq, Lv, W.sym));
        // The channel is screwed to each stud through its flange, and the board is screwed to the channel between
        // the studs, never to the studs themselves
        var cs = ctx.studs || [];
        cs.forEach(function (c, j) {
          o.push(screw(at(0.12 * rq, c), at(-1 * rq, c)));
          if (ctx.board && j + 1 < cs.length) o.push(screw(at(w + ctx.board, (c + cs[j + 1]) / 2), at(w * 0.35, (c + cs[j + 1]) / 2)));
        });
      } else {
        // As many channels as fit at their spacing, at least 4" in from the cut ends. Each shows its profile: the
        // flange on the framing, the web standing off, the face that carries the board, and the board screw into it
        var rsp = (l.sp || m.sp || 24) * rq,
          rn = Math.max(1, Math.floor((Lv - 8 * rq) / rsp) + 1),
          s0 = (Lv - (rn - 1) * rsp) / 2 - 1.1 * rq;
        // The face of the studs or joists beyond the cut, which the channels are fixed to
        o.push(line(us, 0, us, Lv, W.sym));
        for (var ri = 0; ri < rn; ri++) {
          var v0 = s0 + ri * rsp;
          o.push(path([at(0, v0), at(0, v0 + 0.625 * rq), at(w, v0 + 0.9 * rq), at(w, v0 + 2.15 * rq), at(w - 0.15 * rq, v0 + 2.25 * rq)], 'fill="none" stroke="#000" stroke-width="' + bold + '" stroke-linejoin="miter"'));
          if (ctx.board) o.push(screw(at(w + ctx.board, v0 + 1.6 * rq), at(w * 0.35, v0 + 1.6 * rq)));
        }
      }
    }
    if (k === "ply") {
      var id = ctx.id + "p",
        o0 = P(u0, 0);
      ctx.defs.push(plyDef(id, o0[0], o0[1], ctx.vertical ? 90 : ctx.deg));
      o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#' + id + ')"'));
    }
    if (k === "stucco") {
      // Stucco: dense fine stipple, a heavy lath zigzag with its line, a straight line inside the face, an uneven outer face
      o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#hdots)"'));
      var la = Math.min(3.6, w * 0.25),
        z = [];
      for (var _v3 = 0, n = 0; _v3 <= Lv; _v3 += 3.6, n++) z.push([u0 + w - (n % 2 ? la : 0), _v3]);
      o.push(path(z, 'fill="none" stroke="#000" stroke-width="' + W.heavy + '" stroke-linejoin="miter"'));
      o.push(line(u0 + w - la - 2.6, 0, u0 + w - la - 2.6, Lv, W.heavy));
      o.push(line(u0 + 2.2, 0, u0 + 2.2, Lv, W.heavy));
      var sd = 3;
      var rnd = function () {
        return (sd = (sd * 9301 + 49297) % 233280) / 233280;
      };
      var _face = [];
      for (var _v4 = 0; _v4 <= Lv; _v4 += 1.2) _face.push([u0 + 0.6 * rnd(), _v4]);
      o.push(path(_face, 'fill="none" stroke="#000" stroke-width="' + W.heavy + '" stroke-linejoin="round"'));
    }
    if (k === "dots") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#' + (l.m === "ncdeck" ? "hgridf" : "hgrid") + ')"'));
    if (k === "conc") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#hconc)"'));
    if (k === "gravel") o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#hgrav)"'));
    if (k === "brick") {
      o.push(rect(u0, u0 + w, 0, Lv, 'fill="url(#hbr)"'));
      // Measured: courses 8/3", joints 0.41" with 0.3 lines face to face, tooled joints curve 2.2pt toward the interior
      // (concave on the exterior face, a bulge on the cavity face), on a chord 8.1pt long
      var course = (ctx.plan ? 8 : 8 / 3) * S18,
        joint = 0.41 * S18,
        sag = 2.2,
        ch = 8.1,
        rr = (ch * ch / 4 + sag * sag) / (2 * sag),
        th = Math.asin(ch / 2 / rr);
      for (var _v5 = course - joint; _v5 < Lv; _v5 += course) {
        var vc = _v5 + joint / 2;
        o.push(rect(u0, u0 + w, _v5, _v5 + joint, 'fill="#fff"') + rect(u0, u0 + w, _v5, _v5 + joint, 'fill="url(#hmortar)"'));
        o.push(line(u0, _v5, u0 + w, _v5, W.sym) + line(u0, _v5 + joint, u0 + w, _v5 + joint, W.sym));
        for (var _i6 = 0, _ref3 = [u0, u0 + w]; _i6 < _ref3.length; _i6++) {
          var x0 = _ref3[_i6];
          var arc = [];
          for (var _n = 0; _n <= 12; _n++) {
            var _a = -th + 2 * th * _n / 12;
            arc.push([x0 + sag - rr + rr * Math.cos(_a), vc + rr * Math.sin(_a)]);
          }
          var over = ctx.over || o;
          over.push(path([[x0, vc - ch / 2]].concat(arc, [[x0, vc + ch / 2], [x0, vc - ch / 2]]), 'fill="#fff" stroke="#fff" stroke-width="' + (W.heavy + 0.6) + '"'));
          over.push(path(arc, 'fill="none" stroke="#000" stroke-width="' + W.heavy + '" stroke-linejoin="round"'));
        }
      }
    }
    // Siding on the far side of the wall faces the other way: its butts and outer face are mirrored through the layer
    var fu = function (x) {
      return ctx.flip ? 2 * u0 + w - x : x;
    };
    if (k === "lap" && ctx.plan) o.push(rect(fu(u0 + w * 0.26), fu(u0 + w * 0.69), 0, Lv, 'fill="' + C.clad + '" stroke="#000" stroke-width="' + W.heavy + '"'));
    if (k === "lap" && !ctx.plan) {
      // Lap siding, measured from the details: leaning boards 1.19 exposures long, 6" exposure, tops against the strapping
      var exp = 6 * S18,
        len = 1.186 * exp;
      for (var _v6 = -len; _v6 < Lv + len; _v6 += exp) {
        var _pts = [[u0 + w * 0.943, _v6], [u0 + w * 0.523, _v6], [u0, _v6 + len], [u0 + w * 0.432, _v6 + len]].map(function (p) {
          return [fu(p[0]), p[1]];
        });
        o.push(inClip(path(_pts.concat([_pts[0]]), 'fill="' + C.clad + '" stroke="#000" stroke-width="' + W.heavy + '" stroke-linejoin="miter"')));
      }
    }
    if (k === "profile" && ctx.plan) {
      // Profiled steel cladding cut in plan: the trapezoid ribs, 7.2" pitch, as deep as the layer is drawn
      var pitch = 7.2 * S18,
        _z = [];
      for (var _v7 = -pitch; _v7 < Lv + pitch; _v7 += pitch) _z.push([u0 + w, _v7], [u0 + w, _v7 + pitch * 0.3], [u0, _v7 + pitch * 0.42], [u0, _v7 + pitch * 0.78], [u0 + w, _v7 + pitch * 0.9]);
      o.push(inClip(path(_z, 'fill="none" stroke="#000" stroke-width="' + W.heavy + '" stroke-linejoin="miter"')));
    }
    if (k === "profile" && !ctx.plan) {
      // Profiled steel cladding in section: the outer face, and the hidden rib line dashed inside it
      o.push(line(u0, 0, u0, Lv, W.heavy));
      o.push(line(u0 + w * 0.8 - 1.2, 0, u0 + w * 0.8 - 1.2, Lv, W.heavy, "9.1 4.1") + line(u0 + w * 0.8, 0, u0 + w * 0.8, Lv, W.heavy));
    }
    if (k === "cmp") o.push(line(u0, 0, u0, Lv, W.lead) + line(u0 + w, 0, u0 + w, Lv, W.lead));
    if (k === "rpanel") {
      // Metal roof panel: top skin, the rib depth, the underside drawn solid with the hidden rib dashed on it, then the ventilated air gap
      var ud = u0 + w * 0.62;
      o.push(line(u0, 0, u0, Lv, W.heavy) + line(ud, 0, ud, Lv, W.heavy) + line(ud - 1.2, 0, ud - 1.2, Lv, W.heavy, "6 2.9"));
    }
    if (k === "shingle") {
      // Asphalt shingles: black lines through the layer, an outlined tab at each 5" course
      var p = 5 * S18,
        _n2 = 3;
      for (var q = 1; q <= _n2; q++) o.push(line(u0 + w * q / _n2, 0, u0 + w * q / _n2, Lv, W.sym));
      for (var _v8 = p * 0.3; _v8 < Lv; _v8 += p) o.push(inClip(rect(u0 + w / _n2 - Math.min(1.7, w / _n2), u0 + w / _n2, _v8, _v8 + 36, 'fill="#fff" stroke="#000" stroke-width="' + W.sym + '"')));
    }
    if (k === "wrb") o.push(line(u0 + w / 2, 0, u0 + w / 2, Lv, W.heavy, "14.4 2.5 0 2.5"));
    if (k === "vcl") o.push(line(u0 + w / 2, 0, u0 + w / 2, Lv, W.lead, "17.5 8.4"));
    if (k === "abi") o.push(line(u0 + w / 2, 0, u0 + w / 2, Lv, 1.4));
    if (k === "under") o.push(line(u0 + w / 2, 0, u0 + w / 2, Lv, W.heavy, "18 9"));
    return o.join("");
  }
  var soft = function (k) {
    return /^(wrb|vcl|under|abi|gap)$/.test(k);
  };
  var clad = function (k) {
    return /^(lap|profile|cmp|rpanel|shingle|stucco)$/.test(k);
  };
  var insul = function (k) {
    return /^(board|cavity|batt)$/.test(k);
  };
  var drawnW = function (l) {
    var k = mat(l.m).k;
    return k === "vcl" ? 5 : k === "wrb" ? 4 : soft(k) && k !== "gap" ? 3 : Math.max(l.t * S18, 1.5);
  };

  // ---------- The whole drawing ----------
  // The framed cavity of a list: the layer that names framing (or the first batt or joist layer), with any unnamed gap after it
  function coreRange(layers) {
    var c = layers.findIndex(function (l) {
      return l.fx || String(l.frame || "").trim();
    });
    if (c < 0) c = layers.findIndex(function (l) {
      return /^(batt|joist)$/.test(mat(l.m).k);
    });
    if (c < 0) return [-1, -1, -1];
    var air = function (l) {
      return l && !l.fx && l.frame === undefined && (l.ca && mat(l.m).k === "gap" || (mat(l.m).k === "gap" || l.m === layers[c].m) && !String(l.text || "").trim());
    };
    var e = c;
    while (air(layers[e + 1])) e++;
    var a = c;
    if (e === c) while (air(layers[a - 1])) a--;
    return [a, e, c];
  }
  // ---------- Framing in plan: studs and joists cut through, from the guided answers or the framing text ----------
  // fx on a cavity layer: { mat: wood | steel | ijoist, ft: std | adv | stag | dbl, sp: spacing in inches, d: depth in inches }
  function parseFrame(t) {
    t = String(t || "");
    if (!t.trim()) return null;
    var sp = +((t.match(/@\s*([\d.]+)\s*"/) || [])[1] || 16);
    var mat = /steel/i.test(t) ? "steel" : /i-?joist/i.test(t) ? "ijoist" : "wood";
    var ft = /stagger/i.test(t) ? "stag" : /double/i.test(t) ? "dbl" : "std";
    return {
      mat: mat,
      ft: ft,
      sp: sp
    };
  }
  function framingOf(bands) {
    var i = bands.findIndex(function (b) {
      return b.l.fx || String(b.l.frame || "").trim();
    });
    if (i < 0) i = bands.findIndex(function (b) {
      return /^(batt|gap)$/.test(b.m.k) && b.l.t >= 2.5;
    });
    if (i < 0 || bands[i].m.k === "joist") return null;
    var b = bands[i],
      fx = Object.assign({
        mat: "wood",
        ft: "std",
        sp: 16
      }, b.l.frame !== undefined ? parseFrame(b.l.frame) || {} : {}, b.l.fx || {});
    // The framing spans the cavity: this layer and the air space left behind a part fill
    var w = b.w,
      u0 = b.u0;
    var n = bands[i + 1],
      pv = bands[i - 1],
      air = function (x) {
        // The air beside a part fill, or the same insulation in the second row of staggered studs
        // or a vent space kept under a roof deck (ca), which is named but still sits between the rafters
        return x && !x.l.fx && x.l.frame === undefined && (x.l.ca && x.m.k === "gap" || (x.m.k === "gap" || x.l.m === b.l.m) && !String(x.l.text || "").trim());
      };
    if (b.m.k !== "gap" && air(n)) w += n.w;else if (b.m.k !== "gap" && air(pv)) {
      u0 = pv.u0;
      w += pv.w;
    }
    return Object.assign(fx, {
      u0: u0,
      w: w
    });
  }
  // A closed outline through local points, placed by P
  function polyAt(P, pts, attr) {
    return '<path d="' + pts.map(function (p, i) {
      var q = P(p[0], p[1]);
      return (i ? "L" : "M") + f(q[0]) + "," + f(q[1]);
    }).join("") + 'Z" ' + attr + "/>";
  }
  // Strapping in plan: cut 1x3s over each stud, drawn like all cut lumber. Under floor joists it runs across
  // them, so the view across the joists shows it lengthwise as one continuous member.
  function strapSvg(bands, fr, Lv, P, type) {
    var o = [],
      sp = fr.sp * S18,
      sw = 2.5 * S18;
    var poly = function (pts, attr) {
      return polyAt(P, pts, attr);
    };
    var line = function (a, c, b, d) {
      var p = P(a, c),
        q = P(b, d);
      return '<path d="M' + f(p[0]) + "," + f(p[1]) + "L" + f(q[0]) + "," + f(q[1]) + '" stroke="#000" stroke-width="' + W.sym + '"/>';
    };
    for (var _i8 = 0; _i8 < bands.length; _i8++) {
      var b = bands[_i8];
      if (b.m.k === "gap" && /attachment/i.test(b.l.text || "")) {
        // Intermittent cladding attachment: a Z clip at each stud line
        for (var n = 0; n < (fr.n || 4); n++) {
          var v = (0.25 + n) * sp,
            fl = 1.5 * S18,
            d = "M" + [[b.u0 + 1, v - fl], [b.u0 + 1, v], [b.u0 + b.w - 1, v], [b.u0 + b.w - 1, v + fl]].map(function (p) {
              return f(P(p[0], p[1])[0]) + "," + f(P(p[0], p[1])[1]);
            }).join("L");
          o.push('<path d="' + d + '" fill="none" stroke="#000" stroke-width="' + W.heavy * 1.4 + '" stroke-linejoin="miter"/>');
        }
        continue;
      }
      if (b.l.m !== "strap") continue;
      var a = b.u0,
        c = b.u0 + b.w;
      if (type === "floor") {
        o.push(poly([[a, 0], [c, 0], [c, Lv], [a, Lv]], 'fill="' + C.wood + '" stroke="#000" stroke-width="' + W.heavy + '"'));
        continue;
      }
      for (var _n3 = 0; _n3 < (fr.n || 4); _n3++) {
        var _v9 = (0.25 + _n3) * sp - sw / 2;
        o.push(poly([[a, _v9], [c, _v9], [c, _v9 + sw], [a, _v9 + sw]], 'fill="' + C.wood + '" stroke="#000" stroke-width="' + W.heavy + '"') + line(a, _v9, c, _v9 + sw) + line(a, _v9 + sw, c, _v9));
      }
    }
    return o.join("");
  }
  // Where the cut members sit: c is each member's centre along the wall or floor, h half its width, tip a clear
  // place for a leader (off the X crossing of cut lumber, inside a steel C). full: the member spans the
  // whole cavity, so each bay holds its own batt. A steel C is filled: its batt stops only at the web.
  // Where the first of a row of joists sits, so the row is centred in the drawing length Lv
  function joistStart(Lv, sp, face) {
    var n = Math.max(1, Math.floor((Lv - face) / sp) + 1);
    return (Lv - (n - 1) * sp) / 2;
  }
  function members(fr) {
    var sp = fr.sp * S18,
      c = [];
    for (var k = 0; k < (fr.n || 4); k++) c.push((0.25 + k) * sp);
    var D = fr.w;
    var h = (fr.mat === "steel" ? 0.8125 : fr.mat === "ijoist" ? 0.1875 : 0.75) * S18;
    var full = fr.mat === "steel" || fr.mat === "ijoist" || !/^(stag|dbl)$/.test(fr.ft);
    var tip = function (v) {
      return fr.mat === "steel" ? [fr.u0 + D * 0.3, v] : fr.mat === "ijoist" ? [fr.u0 + 0.75 * S18, v + 0.6 * S18] : /^(stag|dbl)$/.test(fr.ft) ? [fr.u0 + 3.5 * S18 * 0.25, v] : [fr.u0 + D * 0.25, v];
    };
    var keep = (fr.mat === "steel" ? 0.8125 : fr.mat === "ijoist" ? 1.25 : 0.75) * S18;
    return {
      c: c,
      h: h,
      full: full,
      tip: tip,
      keep: keep,
      bays: function (Lv) {
        var e = [-1e4].concat(c.flatMap(function (v) {
            return fr.mat === "steel" ? [v - h, v - h + 2.2] : [v - h, v + h];
          }), [Lv + 1e4]),
          out = [];
        for (var i = 0; i < e.length; i += 2) out.push([Math.max(e[i], -2 * S18), Math.min(e[i + 1], Lv + 2 * S18)]);
        return out;
      }
    };
  }
  function framingSvg(fr, Lv, P) {
    var o = [],
      u0 = fr.u0,
      D = fr.w,
      sp = fr.sp * S18;
    var poly = function (pts, attr) {
      return polyAt(P, pts, attr);
    };
    var line = function (a, c, b, d, wt) {
      var p = P(a, c),
        q = P(b, d);
      return '<path d="M' + f(p[0]) + "," + f(p[1]) + "L" + f(q[0]) + "," + f(q[1]) + '" stroke="#000" stroke-width="' + wt + '"/>';
    };
    // A cut wood member: white (or wood colour), heavy outline, a light cross corner to corner
    var wood = function (a, b, v, fw) {
      o.push(poly([[a, v], [b, v], [b, v + fw], [a, v + fw]], 'fill="' + C.wood + '" stroke="#000" stroke-width="' + W.heavy + '"'));
      o.push(line(a, v, b, v + fw, W.sym) + line(a, v + fw, b, v, W.sym));
    };
    var t15 = 1.5 * S18,
      t35 = 3.5 * S18;
    for (var n = 0; n < (fr.n || 4); n++) {
      var v = 0.25 * sp + n * sp - t15 / 2;
      if (fr.mat === "steel") {
        // C stud: web through the wall, 1⅝" flanges on both faces, ½" lips turned in
        // Drawn as one bold line set just inside the faces so the C reads against the boards and the batt
        var fl = 1.625 * S18,
          lip = 0.5 * S18,
          g = 1.1,
          vw = v + t15 / 2 - fl / 2;
        var pts = [[u0 + lip, vw + fl], [u0 + g, vw + fl], [u0 + g, vw + g], [u0 + D - g, vw + g], [u0 + D - g, vw + fl], [u0 + D - lip, vw + fl]];
        var d = pts.map(function (p, i) {
          return (i ? "L" : "M") + f(P(p[0], p[1])[0]) + "," + f(P(p[0], p[1])[1]);
        }).join("");
        o.push('<path d="' + d + '" fill="none" stroke="#000" stroke-width="2.2" stroke-linejoin="miter"/>');
      } else if (fr.mat === "ijoist") {
        // I-joist: 2½" by 1½" flanges, ⅜" web
        var fw = 2.5 * S18,
          web = 0.375 * S18,
          _vw = v + t15 / 2 - fw / 2;
        wood(u0, u0 + t15, _vw, fw);
        wood(u0 + D - t15, u0 + D, _vw, fw);
        o.push(poly([[u0 + t15, _vw + fw / 2 - web / 2], [u0 + D - t15, _vw + fw / 2 - web / 2], [u0 + D - t15, _vw + fw / 2 + web / 2], [u0 + t15, _vw + fw / 2 + web / 2]], 'fill="' + (C.ply || "#fff") + '" stroke="#000" stroke-width="' + W.heavy + '"'));
      } else if (fr.ft === "stag") {
        // Staggered: 2x4 studs at the spacing on each face, offset half a bay
        wood(u0, u0 + t35, v, t15);
        if (n < (fr.n || 4) - 1) wood(u0 + D - t35, u0 + D, v + sp / 2, t15);
      } else if (fr.ft === "dbl") {
        wood(u0, u0 + t35, v, t15);
        wood(u0 + D - t35, u0 + D, v, t15);
      } else wood(u0, u0 + D, v, t15);
    }
    return o.join("");
  }
  function draw(st, preview) {
    units = st.units || "both";
    C = st.colour ? COLOUR : PDF;
    textFace = st.font ? "'" + String(st.font).replace(/['"<>&]/g, "") + "', " + FONT : FONT;
    var type = st.type,
      plan = st.view === "plan" && type !== "roof";
    var u = 0;
    var bands = st.layers.map(function (l, i) {
      var w = drawnW(l),
        b = {
          l: l,
          i: i,
          m: mat(l.m),
          u0: u,
          w: w
        };
      u += w;
      return b;
    });
    var T = u;
    // Plan view (walls) and the floor view across the joists: the framing is cut, three bays wide, drawn like a floor
    var fr = plan ? framingOf(bands) : null;
    var geo = type;
    // Plan shows 2 to 5 studs or joists (st.studs, 4 by default): fewer draw each one larger on the slide
    if (fr) fr.n = Math.max(2, Math.min(5, Math.round(+st.studs || 4)));
    // A floor whose joists are drawn in their own layer shows the chosen count across, as a plan does
    var jlay = plan && !fr && type === "floor" ? bands.filter(function (b) { return b.m.k === "joist"; })[0] : null;
    var Lv = (fr ? (fr.n - 0.5) * fr.sp : jlay ? Math.max(2, Math.min(5, Math.round(+st.studs || 4))) * (jlay.l.sp || jlay.m.sp || 16) : type === "wall" ? 24 : 40) * S18;
    var th = type === "roof" ? Math.atan(8 / 12) : 0,
      cs = Math.cos(th),
      sn = Math.sin(th);
    // Walls: exterior on the right, as in the details. Floors and roofs: top layer first.
    // Mirrored walls put the exterior (or side 1) on the left
    var mir = geo === "wall" && st.side === "left";
    var local = geo === "wall" ? mir ? function (a, b) {
      return [a, b];
    } : function (a, b) {
      return [T - a, b];
    } : function (a, b) {
      return [b, a];
    };
    var P = function (a, b) {
      var p = local(a, b);
      return [p[0] * cs - p[1] * sn, p[0] * sn + p[1] * cs];
    };
    var ctx = {
      deg: th * 180 / Math.PI,
      defs: [],
      sweep: mir ? 0 : 1,
      vertical: geo === "wall",
      roof: type === "roof",
      plan: plan,
      // Fasteners (screws) draw unless st.fast is false
      fast: st.fast !== false,
      over: []
    };
    var body = [],
      edges = [],
      hits = [];
    var mem = fr ? members(fr) : null;
    // A floor section that draws its joists cut shows the framing across, as a plan does: resilient channels run along
    // the cut there, fixed to each joist
    var jl = !mem && type === "floor" ? bands.filter(function (b) { return b.m.k === "joist"; })[0] : null, joistsCut = null;
    if (jl) {
      var jsp = (jl.l.sp || jl.m.sp || 16) * S18, jf = 1.5 * S18;
      joistsCut = [];
      for (var jv = joistStart(Lv, jsp, jf); jv < Lv - jf / 2; jv += jsp) joistsCut.push(jv);
    }
    var core = bands.findIndex(function (b) {
      return /^(batt|joist)$/.test(b.m.k) || String(b.l.frame || "").trim() || b.l.fx;
    });
    bands.forEach(function (b, bi) {
      ctx.id = "L" + b.i;
      // A layer past the wall's structure faces the other side
      ctx.flip = b.i > (core >= 0 ? core : (bands.length - 1) / 2);
      // The solid layer on the far side of this one, away from the framing (the board a resilient channel carries)
      var nb = bands[ctx.flip ? bi + 1 : bi - 1];
      ctx.board = nb && !soft(nb.m.k) && nb.m.k !== "rc" ? nb.w : 0;
      ctx.studs = mem ? mem.c : joistsCut;
      ctx.bays = mem && mem.full && b.m.k === "batt" && b.u0 >= fr.u0 - 0.5 && b.u0 + b.w <= fr.u0 + fr.w + 0.5 ? mem.bays(Lv) : null;
      body.push(layerSvg(b.l, b.u0, b.w, Lv, P, ctx));
    });
    // Cut framing goes over the layer faces, so no face line runs through a stud or joist
    var cutSvg = fr ? framingSvg(fr, Lv, P) + strapSvg(bands, fr, Lv, P, type) : "";
    // Faces: heavy where a solid material meets, light between insulation, none in a gap
    for (var j = 0; j <= bands.length; j++) {
      var a = bands[j - 1],
        b = bands[j],
        uu = b ? b.u0 : T;
      var ka = a && a.m.k,
        kb = b && b.m.k;
      if ((!a || soft(ka) || ka === "rc") && (!b || soft(kb) || kb === "rc")) continue;
      // Cladding drawn by its own profile: no outer face line, a light line on the strapping face
      if (clad(ka) || clad(kb)) {
        if (!a || !b || ka === "rpanel" || kb === "rpanel") continue;
        if (ka === "stucco" || kb === "stucco") {
          var _p = P(uu, 0),
            _q = P(uu, Lv);
          edges.push('<path d="M' + f(_p[0]) + "," + f(_p[1]) + "L" + f(_q[0]) + "," + f(_q[1]) + '" stroke="#000" stroke-width="' + W.heavy + '"/>');
          continue;
        }
        var _p2 = P(uu, 0),
          _q2 = P(uu, Lv);
        edges.push('<path d="M' + f(_p2[0]) + "," + f(_p2[1]) + "L" + f(_q2[0]) + "," + f(_q2[1]) + '" stroke="#000" stroke-width="' + W.sym + '"/>');
        continue;
      }
      // An optional finish is drawn dashed, as in the roof details
      var opt = function (x) {
        return x && x.m.k === "plain" && /^optional/i.test(x.l.text || "");
      };
      if (opt(a) || opt(b)) {
        var _p3 = P(uu, 0),
          _q3 = P(uu, Lv);
        edges.push('<path d="M' + f(_p3[0]) + "," + f(_p3[1]) + "L" + f(_q3[0]) + "," + f(_q3[1]) + '" stroke="#000" stroke-width="' + W.sym + '" stroke-dasharray="4.1 2.4"/>');
        continue;
      }
      var light = a && b && insul(ka) && insul(kb);
      var p = P(uu, 0),
        q = P(uu, Lv);
      edges.push('<path d="M' + f(p[0]) + "," + f(p[1]) + "L" + f(q[0]) + "," + f(q[1]) + '" stroke="#000" stroke-width="' + (light ? W.sym : W.heavy) + '"/>');
    }
    if (preview) bands.forEach(function (b) {
      var pts = [P(b.u0 - (b.w < 4 ? 2 : 0), 0), P(b.u0 + b.w + (b.w < 4 ? 2 : 0), 0), P(b.u0 + b.w + (b.w < 4 ? 2 : 0), Lv), P(b.u0 - (b.w < 4 ? 2 : 0), Lv)];
      hits.push('<path data-i="' + b.i + '" d="M' + pts.map(function (p) {
        return f(p[0]) + "," + f(p[1]);
      }).join("L") + 'Z" fill="' + (b.i === st.sel ? "rgba(35,80,216,.12)" : "transparent") + '" stroke="' + (b.i === st.sel ? "#2350D8" : "none") + '" stroke-width="1.2"/>');
    });
    // Break lines: a heavy line past both faces at each cut end, with one Z where it crosses the cavity's outer
    // face, as in the Illustrator details. White fills the Z's notch, so the layers end on the line.
    var ks = st.ks || 1,
      brk = [],
      bk = [];
    if (st.brk) {
      // The Z sits in the middle of the whole assembly (its notch spans -0.78" to +0.46" about zc)
      var zc = T / 2 + 0.16 * S18,
        e = 1.75 * S18;
      [[0, 1], [Lv, -1]].forEach(function (end) {
        var v0 = end[0],
          sg = end[1],
          up = 0.55 * S18 * sg,
          dn = 0.62 * S18 * sg;
        var line = [[-e, v0], [zc - 0.78 * S18, v0], [zc - 0.44 * S18, v0 - up], [zc + 0.11 * S18, v0 + dn], [zc + 0.46 * S18, v0], [T + e, v0]];
        var mask = line.concat([[T + e, v0 - 1.2 * S18 * sg], [-e, v0 - 1.2 * S18 * sg]]).map(function (q) {
          return P(q[0], q[1]);
        });
        var pts = line.map(function (q) {
          return P(q[0], q[1]);
        });
        var d = function (q, close) {
          return "M" + q.map(function (r) {
            return f(r[0]) + "," + f(r[1]);
          }).join("L") + (close ? "Z" : "");
        };
        brk.push('<path d="' + d(mask, true) + '" fill="#fff"/><path d="' + d(pts) + '" fill="none" stroke="#000" stroke-width="' + W.brk + '" stroke-linejoin="miter" stroke-miterlimit="10"/>');
        bk.push.apply(bk, pts);
      });
    }
    var corners = [P(0, 0), P(T, 0), P(0, Lv), P(T, Lv)].concat(bk);
    var bx0 = Math.min.apply(Math, corners.map(function (c) {
        return c[0];
      })),
      bx1 = Math.max.apply(Math, corners.map(function (c) {
        return c[0];
      })),
      by0 = Math.min.apply(Math, corners.map(function (c) {
        return c[1];
      })),
      by1 = Math.max.apply(Math, corners.map(function (c) {
        return c[1];
      }));
    var X0 = bx0,
      X1 = bx1,
      Y0 = by0,
      Y1 = by1;
    var ann = [];
    // Callouts are sized for where the drawing goes: ks scales text, leaders, arrows and circles together, so text can
    // be set in slide points whatever the drawing's scale. parts keeps them as data for native PowerPoint shapes.
    var fs = FS * ks,
      lead = LEAD * ks;
    // How fit() laid the callouts out: { w: text width, beside: key beside the drawing, tight: closer together }
    // The text boxes on the slide are 8% wider than the text (calloutsXml), which a layout chosen for a tight space counts
    var lay = st.lay || {}, room = lay.w ? 1.08 : 1;
    var parts = {
      body: [bx0, by0, bx1, by1],
      labels: [],
      leaders: [],
      circles: [],
      legend: null,
      ks: ks
    };
    var N = bands.length;
    // Where a leader lands in a layer: walls straight across, floors and roofs spread along the length
    var target = function (b, i, vy) {
      var v = vy;
      if (b.m.k === "joist") {
        var sp = (b.l.sp || b.m.sp || 16) * S18;
        v = Math.round((v - sp / 2) / sp) * sp + sp / 2 + sp * 0.5;
        if (v > Lv - 10) v -= sp;
      }
      return P(b.u0 + b.w / 2, Math.max(6, Math.min(Lv - 6, v)));
    };
    // A layer with an empty label shares the callout of the layer above it (stacked boards)
    // A cavity layer can also name its framing, which gets a callout of its own just before the insulation's
    var called = [];
    bands.forEach(function (b) {
      if (String(b.l.frame || "").trim()) called.push(Object.assign({}, b, {
        fr: 1
      }));
      if (String(b.l.text || "").trim()) called.push(b);
    });
    var lab = function (b) {
      return b.fr ? b.l.frame : labelOf(b.l);
    };
    if (st.labels === "text") {
      // Walls: the stud cavity and everything inside it are labelled on the interior side, as in the details
      var cut = geo === "wall" ? called.findIndex(function (b) {
        return /^(batt|joist)$/.test(b.m.k);
      }) : -1;
      var sd = mir ? -1 : 1,
        groups = cut > 0 ? [[called.slice(0, cut), sd], [called.slice(cut), -sd]] : [[called, sd]];
      var _mm = fr ? members(fr) : null;
      // Floors land the joist callout on an inner joist, so the arrows do not crowd the ends
      var tips = _mm ? _mm.c.filter(function (v, k) {
        return geo !== "floor" || k > 0 && k < 3;
      }).map(function (v) {
        return _mm.tip(v);
      }) : [];
      var studs = tips.map(function (t) {
          return t[1];
        }),
        sw = _mm ? _mm.keep + 6 : 0;
      groups.forEach(function (_ref7) {
        var grp = _ref7[0],
          side = _ref7[1];
        var n = grp.length,
          maxW = (lay.w || 150) * ks,
          blocks = grp.map(function (b) {
            return wrap(lab(b), maxW, fs);
          });
        var hts = blocks.map(function (L) {
            return L.length * lead;
          }),
          gap = (lay.tight ? 4 : 9) * ks;
        var total = hts.reduce(function (a, b) {
          return a + b;
        }, 0) + gap * (n - 1);
        var tx = side > 0 ? bx1 + 54 * ks : bx0 - 54 * ks;
        var y = (by0 + by1) / 2 - total / 2;
        var cys = [];
        {
          var yy = y;
          hts.forEach(function (h) {
            cys.push(yy + h / 2);
            yy += h + gap;
          });
        }
        // A wall plan: slide the stack so the framing label sits level with a stud and its leader runs straight
        var fi = grp.findIndex(function (b) {
          return b.fr;
        });
        if (geo === "wall" && fr && fi >= 0) {
          var c = cys[fi],
            k = studs.reduce(function (a, v) {
              return Math.abs(v - c) < Math.abs(a - c) ? v : a;
            }, studs[0]),
            d = k - c;
          y += d;
          for (var _j = 0; _j < n; _j++) cys[_j] += d;
        }
        // Leaders: each label tries places along its layer, nearest the preferred one first. A place is refused
        // when its leader crosses another, or an arrow tip lands on another leader. Framing callouts land on a stud
        // or joist, and other cavity labels stay off them.
        var ex = tx - 17.5 * ks * side,
          segs = [],
          cand = grp.map(function (b, i) {
            var uc = b.u0 + b.w / 2,
              cy = cys[i],
              out = [];
            if (type === "roof") {
              var y0p = P(uc, 0)[1],
                dyv = P(uc, 1)[1] - y0p;
              out.push({
                v: Math.max(6, Math.min(Lv - 6, (cy - y0p) / dyv)),
                c: 0
              });
            } else if (geo === "wall") {
              // Labels stacked higher than the wall: the arrows fan out over it, in the order of the labels
              if (n > 1 && cys[n - 1] - cys[0] > Lv) out.push({
                v: Lv * 0.08 + Lv * 0.84 * i / (n - 1),
                c: 0
              });
              for (var _d = 0; _d <= 150; _d += 4) for (var _i10 = 0, _ref9 = _d ? [1, -1] : [1]; _i10 < _ref9.length; _i10++) {
                var _sg = _ref9[_i10];
                out.push({
                  v: cy + _sg * _d,
                  c: _d
                });
              }
            } else {
              var pv = target(b, b.i, Lv * (0.46 + 0.5 * i / Math.max(1, n - 1)));
              var p0 = pv[0];
              if (p0 > Lv * 0.2 && p0 < Lv * 0.88) out.push({
                v: p0,
                c: 0
              });
              for (var _k = 10; _k < 43; _k++) {
                var v = Lv * _k / 48;
                out.push({
                  v: v,
                  c: Math.abs(v - p0) * 0.04 + 1
                });
              }
            }
            var inCav = fr && b.u0 + b.w > fr.u0 + 1 && b.u0 < fr.u0 + fr.w - 1;
            // Steel panel cut in plan: land on the sheet where it runs flat along the inner face
            if (plan && b.m.k === "profile") {
              var pt = 7.2 * S18;
              return out.filter(function (o) {
                return o.v >= 6 && o.v <= Lv - 6 && (o.v % pt + pt) % pt / pt > 0.45 && (o.v % pt + pt) % pt / pt < 0.75;
              }).map(function (o) {
                var t = P(b.u0 + 0.6, o.v);
                return {
                  tip: t,
                  c: o.c + Math.hypot(t[0] - ex, t[1] - cy) * 0.01
                };
              });
            }
            return out.filter(function (o) {
              return o.v >= 6 && o.v <= Lv - 6;
            }).filter(function (o) {
              return !(b.fr && fr);
            }).filter(function (o) {
              return !b.fr || !fr || studs.some(function (s) {
                return Math.abs(s - o.v) < 0.5;
              });
            }).filter(function (o) {
              return b.fr || !inCav || !fr || _mm.c.every(function (s) {
                return Math.abs(s - o.v) > sw;
              });
            }).map(function (o) {
              var t = P(uc, o.v);
              return {
                tip: t,
                c: o.c + Math.hypot(t[0] - ex, t[1] - cy) * (geo === "floor" ? 0.12 : 0.01)
              };
            }).concat(b.fr && fr ? tips.map(function (s) {
              var t = P(s[0], s[1]);
              return {
                tip: t,
                c: Math.abs(t[1] - cy) + Math.abs(t[0] - ex) * 0.05
              };
            }) : []);
          });
        var cross = function (a, b, c, d) {
          var o = function (p, q, r) {
            return (q[0] - p[0]) * (r[1] - p[1]) - (q[1] - p[1]) * (r[0] - p[0]);
          };
          return o(a, b, c) * o(a, b, d) < 0 && o(c, d, a) * o(c, d, b) < 0;
        };
        var near = function (p, a, b) {
          var dx = b[0] - a[0],
            dy = b[1] - a[1],
            L2 = dx * dx + dy * dy || 1,
            t = Math.max(0, Math.min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / L2));
          return Math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy);
        };
        var bad = function (i, tip, pick) {
          var k = 0;
          var A = [ex, cys[i]];
          pick.forEach(function (q, j) {
            if (j === i || !q) return;
            var B = [ex, cys[j]];
            if (cross(A, tip, B, q.tip)) k++;
            if (near(tip, B, q.tip) < 9 * ks || near(q.tip, A, tip) < 9 * ks) k++;
            if (Math.hypot(tip[0] - q.tip[0], tip[1] - q.tip[1]) < 12 * ks) k++;
            // Two leaders running side by side read as one: keep them at least 5pt apart along their length
            for (var t = 0.15; t <= 1; t += 0.085) {
              var pt = [A[0] + (tip[0] - A[0]) * t, A[1] + (tip[1] - A[1]) * t];
              if (near(pt, B, q.tip) < 6 * ks) {
                k++;
                break;
              }
            }
          });
          return k;
        };
        var pick = grp.map(function () {
          return null;
        });
        for (var pass = 0; pass < 4; pass++) grp.forEach(function (b, i) {
          var best = null,
            bs = 1e9;
          for (var _i12 = 0, _cand$i2 = cand[i]; _i12 < _cand$i2.length; _i12++) {
            var _c = _cand$i2[_i12];
            var sc = bad(i, _c.tip, pick) * 1000 + _c.c;
            if (sc < bs) {
              bs = sc;
              best = _c;
            }
          }
          pick[i] = best || {
            tip: P(b.u0 + b.w / 2, Lv / 2)
          };
        });
        blocks.forEach(function (L, i) {
          var cy = cys[i],
            yy = cy - hts[i] / 2;
          L.forEach(function (t, j) {
            return ann.push('<text x="' + f(tx) + '" y="' + f(yy + j * lead + fs * 0.8) + '" font-family="' + textFace + '" font-size="' + f(fs) + '"' + (side < 0 ? ' text-anchor="end"' : "") + ">" + esc(t) + "</text>");
          });
          var wmax = Math.max.apply(Math, L.map(function (t) {
            return tw(t, fs);
          }));
          parts.labels.push({
            x: side > 0 ? tx : tx - wmax,
            y: yy,
            w: wmax,
            h: hts[i],
            lines: L,
            right: side < 0
          });
          if (side > 0) X1 = Math.max(X1, tx + wmax * room);else X0 = Math.min(X0, tx - wmax * room);
          var sx = tx - 4 * ks * side,
            tg = pick[i].tip;
          var dx = tg[0] - ex,
            dy = tg[1] - cy,
            len = Math.hypot(dx, dy) || 1,
            ux = dx / len,
            uy = dy / len;
          var ah = 9 * ks,
            aw = 1.5 * ks,
            bxp = tg[0] - ux * ah,
            byp = tg[1] - uy * ah;
          ann.push('<path d="M' + f(sx) + "," + f(cy) + "H" + f(ex) + "L" + f(bxp) + "," + f(byp) + '" fill="none" stroke="#000" stroke-width="' + f(W.lead * ks) + '"/>');
          ann.push('<path d="M' + f(tg[0]) + "," + f(tg[1]) + "L" + f(bxp - uy * aw) + "," + f(byp + ux * aw) + "L" + f(bxp + uy * aw) + "," + f(byp - ux * aw) + 'Z" fill="#000"/>');
          parts.leaders.push({
            pts: [[sx, cy], [ex, cy], [tg[0], tg[1]]],
            w: W.lead * ks,
            head: "fill"
          });
          Y0 = Math.min(Y0, yy);
          Y1 = Math.max(Y1, yy + hts[i]);
        });
      });
    } else {
      // Numbers: circles in a row outside the exterior face, straight leaders square to the layers, open arrows
      var R = 9.55 * ks,
        step = (lay.tight ? 21 : 27) * ks;
      var _out = 44 * ks; // circle centres sit this far beyond the exterior face
      var order = type === "wall" ? called.slice().reverse() : called;
      // Roofs and floors: the row starts a third along, or earlier when it would run past the far end
      var row = step * 1.15 * (order.length - 1),
        start = Math.min(Lv * 0.35, Math.max(Lv * 0.96 - row, (Lv - row) / 2));
      var vs = order.map(function (b, i) {
        return geo === "wall" ? Lv / 2 - step * (order.length - 1) / 2 + step * i : start + step * 1.15 * i;
      });
      // In plan the framing number lands on a stud or joist: slide the row to the nearest one
      var fi = order.findIndex(function (b) {
          return b.fr;
        }),
        nm = fr ? members(fr) : null;
      // Only a slide that keeps the whole row on the wall is taken, so no arrow points past a cut end
      var lo = Lv * 0.04,
        hi = Lv * 0.96;
      if (nm && fi >= 0) {
        var d = null;
        nm.c.map(nm.tip).forEach(function (x) {
          var dd = x[1] - vs[fi];
          if (vs[0] + dd >= lo && vs[vs.length - 1] + dd <= hi && (d === null || Math.abs(dd) < Math.abs(d))) d = dd;
        });
        for (var _j2 = 0; _j2 < vs.length; _j2++) vs[_j2] += d || 0;
      }
      // When the row is longer than the wall, as on a narrow slide, the arrows fan out to land on the wall
      var span = geo === "wall" ? Lv * 0.84 : 0,
        tv = span && order.length > 1 && step * (order.length - 1) > span ? order.map(function (b, i) {
          return Lv * 0.08 + span * i / (order.length - 1);
        }) : vs;
      // Roofs and floors: when big slide text pushes the row past the far end, the arrows fan back onto the layers
      if (geo !== "wall" && order.length > 1 && vs[vs.length - 1] > hi) tv = order.map(function (b, i) {
        return Math.max(lo, vs[0]) + (hi - Math.max(lo, vs[0])) * i / (order.length - 1);
      });
      // Each arrow lands on the drawing, and the framing arrow on a stud
      tv = tv.map(function (v) { return Math.max(lo, Math.min(hi, v)); });
      if (nm && fi >= 0) {
        var tf = nm.c.map(nm.tip).reduce(function (a, x) {
          return Math.abs(x[1] - tv[fi]) < Math.abs(a[1] - tv[fi]) ? x : a;
        }, nm.tip(nm.c[1]));
        tv[fi] = tf[1];
      }
      order.forEach(function (b, i) {
        var _nm$c$find;
        var v = vs[i],
          w2 = tv[i];
        var c = P(-_out, v),
          tg = b.fr && nm ? P(nm.tip((_nm$c$find = nm.c.find(function (x) {
            return Math.abs(nm.tip(x)[1] - w2) < 0.5;
          })) != null ? _nm$c$find : nm.c[1])[0], w2) : P(b.u0 + Math.min(b.w / 2, b.w - 2), w2);
        var dx = tg[0] - c[0],
          dy = tg[1] - c[1],
          len = Math.hypot(dx, dy),
          ux = dx / len,
          uy = dy / len;
        var s = [c[0] + ux * R, c[1] + uy * R];
        var hw = W.heavy * ks,
          a = 3.4 * ks;
        ann.push('<path d="M' + f(s[0]) + "," + f(s[1]) + "L" + f(tg[0]) + "," + f(tg[1]) + '" fill="none" stroke="#000" stroke-width="' + f(hw) + '"/>');
        var a1 = [tg[0] - ux * a - uy * a, tg[1] - uy * a + ux * a],
          a2 = [tg[0] - ux * a + uy * a, tg[1] - uy * a - ux * a];
        ann.push('<path d="M' + f(a1[0]) + "," + f(a1[1]) + "L" + f(tg[0]) + "," + f(tg[1]) + "L" + f(a2[0]) + "," + f(a2[1]) + '" fill="none" stroke="#000" stroke-width="' + f(hw) + '"/>');
        ann.push('<circle cx="' + f(c[0]) + '" cy="' + f(c[1]) + '" r="' + f(R) + '" fill="#fff" stroke="#000" stroke-width="' + f(hw * 1.6) + '"/><text x="' + f(c[0]) + '" y="' + f(c[1] + 4.4 * ks) + '" text-anchor="middle" font-family="' + textFace + '" font-size="' + f(12.6 * ks) + '">' + (i + 1) + "</text>");
        parts.leaders.push({
          pts: [s, [tg[0], tg[1]]],
          w: hw,
          head: "open"
        });
        parts.circles.push({
          cx: c[0],
          cy: c[1],
          r: R,
          n: i + 1,
          w: hw * 1.6,
          fs: 12.6 * ks
        });
        X0 = Math.min(X0, c[0] - R - 2 * ks);
        X1 = Math.max(X1, c[0] + R + 2 * ks);
        Y0 = Math.min(Y0, c[1] - R - 2 * ks);
        Y1 = Math.max(Y1, c[1] + R + 2 * ks);
      });
      // On a slide a tall wall keeps its key beside it, so the key does not crowd the drawing down
      var beside = st.ks && (geo === "wall" || lay.beside),
        lx = beside ? X1 + (lay.tight ? 16 : 30) * ks : X0,
        X1d = X1,
        Y1d = Y1;
      var y = beside ? Y0 + fs : Y1 + 22 * ks;
      var X00 = X0;
      X0 = lx;
      var ind = 16 * ks,
        lg = {
          x: X0,
          y: y - fs * 0.8,
          ind: ind,
          items: []
        };
      order.forEach(function (b, i) {
        var L = wrap(lab(b), (lay.w || 230) * ks, fs);
        L.forEach(function (t, j) {
          ann.push('<text x="' + f(X0 + ind) + '" y="' + f(y + j * lead) + '" font-family="' + textFace + '" font-size="' + f(fs) + '">' + (j ? "" : '<tspan x="' + f(X0) + '">' + (i + 1) + '.</tspan><tspan x="' + f(X0 + ind) + '">') + esc(t) + (j ? "" : "</tspan>") + "</text>");
          X1 = Math.max(X1, X0 + ind + tw(t, fs));
        });
        lg.items.push({
          n: i + 1,
          lines: L
        });
        y += L.length * lead + 3 * ks;
      });
      lg.w = X1 - X0;
      lg.h = y - lg.y;
      parts.legend = lg;
      X0 = Math.min(X00, X0);
      X1 = Math.max(lx + lg.w * room, X1d);
      Y1 = beside ? Math.max(Y1d, y) : y;
    }
    var pad = (lay.tight ? 4 : 10) * ks,
      vb = [X0 - pad, Y0 - pad, X1 - X0 + 2 * pad, Y1 - Y0 + 2 * pad].map(f);
    // The drawing alone, for a picture under native callouts
    var bvb = [bx0, by0, bx1 - bx0, by1 - by0].map(f),
      dd = "<defs>" + defs(ctx.deg) + ctx.defs.join("") + "</defs>";
    parts.svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="' + bvb.join(" ") + '" width="' + bvb[2] + '" height="' + bvb[3] + '">' + dd + '<rect x="' + bvb[0] + '" y="' + bvb[1] + '" width="' + bvb[2] + '" height="' + bvb[3] + '" fill="#fff"/>' + body.join("") + edges.join("") + cutSvg + ctx.over.join("") + brk.join("") + "</svg>";
    parts.box = [X0, Y0, X1, Y1];
    parts.pad = pad;
    if (ctx.deg) parts.svg = parts.svg.replace(/(id="|url\(#)(h[a-z0-9]+)/g, "$1$2r");
    draw.parts = parts;
    var out = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="' + vb.join(" ") + '" width="' + vb[2] + '" height="' + vb[3] + '"><defs>' + defs(ctx.deg) + ctx.defs.join("") + '</defs><rect x="' + vb[0] + '" y="' + vb[1] + '" width="' + vb[2] + '" height="' + vb[3] + '" fill="#fff"/>' + body.join("") + edges.join("") + cutSvg + ctx.over.join("") + brk.join("") + ann.join("") + hits.join("") + "</svg>";
    return ctx.deg ? out.replace(/(id="|url\(#)(h[a-z0-9]+)/g, "$1$2r") : out;
  }
  // A small swatch of a material, drawn with the same code. The material fills a 3:1 box (membranes keep their
  // own width), the pattern keeps its real scale, and line weights are scaled so every icon reads alike.
  function swatch(id, colour) {
    C = colour ? COLOUR : PDF;
    var m = mat(id),
      thin = soft(m.k) && m.k !== "gap";
    var L = {
        lap: 240,
        shingle: 200,
        brick: 150,
        joist: 420,
        gravel: 140,
        conc: 140,
        profile: 90,
        rpanel: 90,
        batt: 150
      }[m.k] || 90,
      H = L / 3;
    var w = thin ? drawnW(ST.assemblyLib.Ly(id)) : H,
      top = (H - w) / 2;
    var l = Object.assign({}, ST.assemblyLib.Ly(id), thin ? {} : {
      t: w / S18
    });
    var ctx = {
      defs: [],
      id: "s" + id,
      sweep: 1,
      vertical: false,
      over: []
    };
    var P = function (a, b) {
      return [b, top + a];
    };
    var lay = layerSvg(l, 0, w, L, P, ctx);
    var face = thin || clad(m.k) ? "" : '<path d="M0,' + top + "H" + L + "M0," + (top + w) + "H" + L + '" stroke="#000" stroke-width="' + W.heavy * 2 + '"/>';
    var k = L / 90;
    var svg = '<svg class="as-sw" viewBox="0 0 ' + L.toFixed(2) + " " + H.toFixed(2) + '"><defs>' + ctx.defs.join("") + '</defs><rect width="' + L + '" height="' + H + '" fill="#fff"/>' + lay + face + ctx.over.join("") + "</svg>";
    return svg.replace(/stroke-width="([\d.]+)"/g, function (a, v) {
      return 'stroke-width="' + (+v * k).toFixed(2) + '"';
    });
  }

  // ---------- Fitting a box: the drawing scaled to fit, callouts set in points ----------
  // Callouts keep their size in points, so the drawing scale k (box points per drawing point) is the largest at which
  // the drawing and its callouts fit the box. The callouts are laid out as on the detail sheets, unless that takes
  // the drawing under half the size it has alone: then the layout that leaves it largest. fits is false when no layout
  // leaves a readable drawing. k0 keeps a scale the drawing already has, in the
  // layout it already has (lay0) or else the first that fits.
  var MIN = 0.25; // the smallest readable drawing: half inch gypsum is 2.25 pt thick
  // The first is the usual layout. Walls always have their key beside them.
  function layouts(st) {
    var out = [{}], beside = st.type === "wall" ? [false] : [true, false], text = st.labels === "text";
    [false, true].forEach(function (tight) {
      (text ? [false] : beside).forEach(function (b) {
        (text ? [115, 90] : [230, 160, 270, 320]).forEach(function (w) { out.push({ w: w, beside: b, tight: tight }); });
      });
    });
    return out;
  }
  function fit(st, bw, bh, pt, k0, lay0) {
    // Detail layout: callouts placed and sized as on the detail sheets, the whole scaled to fit, so text follows the scale
    if (st.out === "drawing") {
      var dst = Object.assign({}, st);
      delete dst.ks;
      var dsvg = draw(dst, false),
        dp = draw.parts,
        dx0 = dp.box[0] - 10,
        dy0 = dp.box[1] - 10,
        dW = dp.box[2] - dp.box[0] + 20,
        dH = dp.box[3] - dp.box[1] + 20,
        dk = k0 || Math.min(bw / dW, bh / dH);
      return {
        k: dk,
        ks: 1,
        pt: FS * dk,
        parts: dp,
        svg: dsvg,
        w: dW * dk,
        h: dH * dk,
        fits: dW * dk <= bw + 0.01 && dH * dk <= bh + 0.01,
        map: function (x, y) {
          return [(x - dx0) * dk, (y - dy0) * dk];
        }
      };
    }
    var at = function (lay, k) {
      var ks = pt / (FS * k), svg = draw(Object.assign({}, st, { ks: ks, lay: lay }), false), parts = draw.parts, pad = parts.pad,
        x0 = parts.box[0] - pad, y0 = parts.box[1] - pad, w = (parts.box[2] - x0 + pad) * k, h = (parts.box[3] - y0 + pad) * k;
      return { k: k, ks: ks, lay: lay, pt: pt, parts: parts, svg: svg, w: w, h: h, fits: w <= bw + 0.01 && h <= bh + 0.01,
        map: function (x, y) { return [(x - x0) * k, (y - y0) * k]; } };
    };
    var all = (lay0 ? [lay0] : []).concat(layouts(st)), best = at(all[0], k0 || MIN), b = best.parts.body, alone = Math.min(bw / (b[2] - b[0]), bh / (b[3] - b[1]));
    for (var i = 0; i < all.length; i++) {
      if (k0) {
        if (best.fits) break;
        var same = at(all[i], k0);
        if (same.fits) best = same;
        continue;
      }
      if (i && best.fits && best.k >= alone / 2) break;
      // Another layout has to leave the drawing a tenth larger
      var t = at(all[i], best.fits ? best.k * (i ? 1.1 : 1) : MIN), hi = alone;
      if (!t.fits) continue;
      best = t;
      while (hi - best.k > best.k * 0.002) {
        t = at(all[i], (best.k + hi) / 2);
        if (t.fits) best = t; else hi = t.k;
      }
    }
    return best;
  }

  // What to say when fit() finds no room for a readable drawing, with the text sizes and callout style that would do
  function noRoom(st, bw, bh, pt) {
    var largest = function (labels) {
      return [18, 14, 12].filter(function (s) { return s <= pt && fit(Object.assign({}, st, { labels: labels }), bw, bh, s).fits; })[0] || 0;
    };
    var other = st.labels === "text" ? "numbers" : "text", same = largest(st.labels), size = largest(other), ways = same ? [same + " pt"] : [];
    if (size > same) ways.push((other === "text" ? "Labels" : "Numbers") + (size < pt ? " at " + size + " pt" : ""));
    return pt + " pt callouts leave no room for a readable drawing. Choose " + (ways.join(" or ") || "a larger area or fewer layers") + ".";
  }

  // ---------- Plain geometry for the slide ----------
  // PowerPoint's Convert to Shape lets go of clipping paths and pattern fills, so batt loops and hatches would spill
  // past their layers. The drawing placed on a slide is rewritten here as plain paths already cut to their layers:
  // clipped groups are cut in place and each pattern fill becomes its own lines, cut to the shape it filled.
  var FLAT_STYLE = ["fill", "stroke", "stroke-width", "stroke-dasharray", "stroke-linecap", "stroke-linejoin", "stroke-miterlimit", "fill-rule"];
  // Path data to subpaths [{ pts: [[x, y]...], closed }], with arcs and curves cut into short straight pieces
  function subpaths(d) {
    var toks = String(d).match(/[a-zA-Z]|-?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?/g) || [], i = 0, out = [], cur = null;
    var x = 0, y = 0, sx = 0, sy = 0, cmd = "";
    var num = function () { return parseFloat(toks[i++]); };
    var add = function (px, py) { if (!cur) { cur = { pts: [[x, y]], closed: false }; out.push(cur); } cur.pts.push([px, py]); x = px; y = py; };
    var arc = function (rx, ry, rot, large, sweep, ex, ey) {
      if (!rx || !ry) { add(ex, ey); return; }
      var ph = rot * Math.PI / 180, c = Math.cos(ph), s = Math.sin(ph);
      var dx = (x - ex) / 2, dy = (y - ey) / 2, x1 = c * dx + s * dy, y1 = -s * dx + c * dy;
      rx = Math.abs(rx); ry = Math.abs(ry);
      var lam = x1 * x1 / (rx * rx) + y1 * y1 / (ry * ry);
      if (lam > 1) { rx *= Math.sqrt(lam); ry *= Math.sqrt(lam); }
      var num2 = rx * rx * ry * ry - rx * rx * y1 * y1 - ry * ry * x1 * x1, den = rx * rx * y1 * y1 + ry * ry * x1 * x1;
      var k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, num2 / den));
      var cx1 = k * rx * y1 / ry, cy1 = -k * ry * x1 / rx;
      var cx = c * cx1 - s * cy1 + (x + ex) / 2, cy = s * cx1 + c * cy1 + (y + ey) / 2;
      var ang = function (ux, uy, vx, vy) { var a = Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy); return a; };
      var t1 = ang(1, 0, (x1 - cx1) / rx, (y1 - cy1) / ry), dt = ang((x1 - cx1) / rx, (y1 - cy1) / ry, (-x1 - cx1) / rx, (-y1 - cy1) / ry);
      if (!sweep && dt > 0) dt -= 2 * Math.PI; else if (sweep && dt < 0) dt += 2 * Math.PI;
      var n = Math.max(4, Math.ceil(Math.abs(dt) / (Math.PI / 18)));
      for (var j = 1; j <= n; j++) {
        var t = t1 + dt * j / n, px = rx * Math.cos(t), py = ry * Math.sin(t);
        if (j === n) add(ex, ey); else add(c * px - s * py + cx, s * px + c * py + cy);
      }
    };
    var curve = function (p) {
      var x0 = x, y0 = y;
      for (var j = 1; j <= 12; j++) {
        var t = j / 12, u = 1 - t;
        if (p.length === 4) add(u * u * x0 + 2 * u * t * p[0] + t * t * p[2], u * u * y0 + 2 * u * t * p[1] + t * t * p[3]);
        else add(u * u * u * x0 + 3 * u * u * t * p[0] + 3 * u * t * t * p[2] + t * t * t * p[4], u * u * u * y0 + 3 * u * u * t * p[1] + 3 * u * t * t * p[3] + t * t * t * p[5]);
      }
    };
    while (i < toks.length) {
      if (/[a-zA-Z]/.test(toks[i])) cmd = toks[i++];
      var rel = cmd === cmd.toLowerCase(), C = cmd.toUpperCase(), ox = rel ? x : 0, oy = rel ? y : 0;
      if (C === "Z") { if (cur) { cur.closed = true; x = sx; y = sy; } cur = null; continue; }
      if (i >= toks.length || /[a-zA-Z]/.test(toks[i])) { i++; continue; }
      if (C === "M") { var mx = num() + ox, my = num() + oy; cur = { pts: [[mx, my]], closed: false }; out.push(cur); x = sx = mx; y = sy = my; cmd = rel ? "l" : "L"; }
      else if (C === "L") { var lx = num() + ox; add(lx, num() + oy); }
      else if (C === "H") add(num() + ox, y);
      else if (C === "V") add(x, num() + oy);
      else if (C === "A") { var a = [num(), num(), num(), num(), num()], ax = num() + ox; arc(a[0], a[1], a[2], a[3], a[4], ax, num() + oy); }
      else if (C === "Q") { var q = [num() + ox, num() + oy, num() + ox, num() + oy]; curve(q); }
      else if (C === "C") { var b = [num() + ox, num() + oy, num() + ox, num() + oy, num() + ox, num() + oy]; curve(b); }
      else i++;
    }
    return out;
  }
  function rectPts(n) {
    var g = function (a) { return parseFloat(n.getAttribute(a)) || 0; }, x = g("x"), y = g("y"), w = g("width"), h = g("height");
    return [{ pts: [[x, y], [x + w, y], [x + w, y + h], [x, y + h]], closed: true }];
  }
  function geometry(n) { return n.localName === "rect" ? rectPts(n) : n.localName === "path" ? subpaths(n.getAttribute("d")) : []; }
  // A transform attribute as a matrix [a, b, c, d, e, f]
  function matrixOf(t) {
    var m = [1, 0, 0, 1, 0, 0], re = /(translate|rotate|scale|matrix)\(([^)]*)\)/g, r;
    var mul = function (n) { m = [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]]; };
    while ((r = re.exec(t || ""))) {
      var v = r[2].split(/[\s,]+/).filter(Boolean).map(Number);
      if (r[1] === "translate") mul([1, 0, 0, 1, v[0] || 0, v[1] || 0]);
      else if (r[1] === "scale") mul([v[0], 0, 0, v.length > 1 ? v[1] : v[0], 0, 0]);
      else if (r[1] === "matrix") mul(v);
      else {
        var a = (v[0] || 0) * Math.PI / 180, c = Math.cos(a), s = Math.sin(a);
        if (v.length > 2) mul([1, 0, 0, 1, v[1], v[2]]);
        mul([c, s, -s, c, 0, 0]);
        if (v.length > 2) mul([1, 0, 0, 1, -v[1], -v[2]]);
      }
    }
    return m;
  }
  var apply = function (m, p) { return [m[0] * p[0] + m[2] * p[1] + m[4], m[1] * p[0] + m[3] * p[1] + m[5]]; };
  // A convex outline as edges that keep the inside on their left
  function clipOf(pts) {
    var A = 0;
    for (var i = 0; i < pts.length; i++) { var p = pts[i], q = pts[(i + 1) % pts.length]; A += p[0] * q[1] - q[0] * p[1]; }
    var P2 = A < 0 ? pts.slice().reverse() : pts;
    return { pts: P2, box: boxOf(P2) };
  }
  function boxOf(pts) {
    var b = [Infinity, Infinity, -Infinity, -Infinity];
    pts.forEach(function (p) { b[0] = Math.min(b[0], p[0]); b[1] = Math.min(b[1], p[1]); b[2] = Math.max(b[2], p[0]); b[3] = Math.max(b[3], p[1]); });
    return b;
  }
  var side = function (a, b, p) { return (b[0] - a[0]) * (p[1] - a[1]) - (b[1] - a[1]) * (p[0] - a[0]); };
  function inside(cl, p) {
    for (var i = 0; i < cl.pts.length; i++) if (side(cl.pts[i], cl.pts[(i + 1) % cl.pts.length], p) < -1e-6) return false;
    return true;
  }
  // The part of segment p to q inside a convex outline, as [t0, t1] along it, or null
  function cutSeg(cl, p, q) {
    var t0 = 0, t1 = 1, dx = q[0] - p[0], dy = q[1] - p[1];
    for (var i = 0; i < cl.pts.length; i++) {
      var a = cl.pts[i], b = cl.pts[(i + 1) % cl.pts.length], ex = b[0] - a[0], ey = b[1] - a[1];
      var fp = ex * (p[1] - a[1]) - ey * (p[0] - a[0]), fd = ex * dy - ey * dx;
      if (Math.abs(fd) < 1e-12) { if (fp < -1e-6) return null; continue; }
      var t = -fp / fd;
      if (fd > 0) t0 = Math.max(t0, t); else t1 = Math.min(t1, t);
      if (t0 > t1 + 1e-9) return null;
    }
    return [t0, t1];
  }
  // Lines cut to every outline: each subpath becomes the runs that stay inside
  function cutLines(subs, clips) {
    var out = [];
    subs.forEach(function (s) {
      var pts = s.closed ? s.pts.concat([s.pts[0]]) : s.pts, run = null;
      if (pts.length === 1) pts = [pts[0], pts[0]];
      for (var i = 0; i + 1 < pts.length; i++) {
        var p = pts[i], q = pts[i + 1], t = [0, 1];
        for (var j = 0; j < clips.length && t; j++) {
          var c = cutSeg(clips[j], [p[0] + (q[0] - p[0]) * t[0], p[1] + (q[1] - p[1]) * t[0]], [p[0] + (q[0] - p[0]) * t[1], p[1] + (q[1] - p[1]) * t[1]]);
          t = c ? [t[0] + (t[1] - t[0]) * c[0], t[0] + (t[1] - t[0]) * c[1]] : null;
        }
        if (!t) { run = null; continue; }
        var a = [p[0] + (q[0] - p[0]) * t[0], p[1] + (q[1] - p[1]) * t[0]], b = [p[0] + (q[0] - p[0]) * t[1], p[1] + (q[1] - p[1]) * t[1]];
        if (run && t[0] < 1e-9) run.push(b); else { run = [a, b]; out.push({ pts: run, closed: false }); }
        if (t[1] < 1 - 1e-9) run = null;
      }
    });
    return out;
  }
  // Filled outlines cut to every outline (Sutherland and Hodgman)
  function cutFill(subs, clips) {
    var out = [];
    subs.forEach(function (s) {
      var poly = s.pts;
      clips.forEach(function (cl) {
        for (var i = 0; i < cl.pts.length && poly.length; i++) {
          var a = cl.pts[i], b = cl.pts[(i + 1) % cl.pts.length], next = [];
          for (var j = 0; j < poly.length; j++) {
            var p = poly[j], q = poly[(j + 1) % poly.length], sp = side(a, b, p), sq = side(a, b, q);
            if (sp >= 0) next.push(p);
            if ((sp >= 0) !== (sq >= 0)) { var t = sp / (sp - sq); next.push([p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t]); }
          }
          poly = next;
        }
      });
      if (poly.length > 2) out.push({ pts: poly, closed: true });
    });
    return out;
  }
  var dOf = function (subs) {
    return subs.map(function (s) { return "M" + s.pts.map(function (p) { return f(p[0]) + "," + f(p[1]); }).join("L") + (s.closed ? "Z" : ""); }).join("");
  };
  function flatten(svg) {
    var doc = new DOMParser().parseFromString(svg, "image/svg+xml"), root = doc.documentElement, ids = {}, out = [];
    Array.prototype.forEach.call(root.querySelectorAll("[id]"), function (n) { ids[n.getAttribute("id")] = n; });
    var ref = function (v) { var m = /url\(#([^)]+)\)/.exec(v || ""); return m ? ids[m[1]] : null; };
    var styleOf = function (n, over) {
      var o = {};
      FLAT_STYLE.forEach(function (a) { if (n.hasAttribute(a)) o[a] = n.getAttribute(a); });
      return Object.assign(o, over || {});
    };
    var emit = function (style, subs) {
      if (!subs.length) return;
      var key = FLAT_STYLE.map(function (a) { return style[a] === undefined ? "" : a + '="' + style[a] + '"'; }).filter(Boolean).join(" "), last = out[out.length - 1];
      if (last && last.key === key) last.d += dOf(subs); else out.push({ key: key, d: dOf(subs) });
    };
    var allIn = function (subs, clips) { return subs.every(function (s) { return s.pts.every(function (p) { return clips.every(function (c) { return inside(c, p); }); }); }); };
    var shape = function (style, subs, clips) {
      var stroked = style.stroke && style.stroke !== "none", filled = style.fill !== "none";
      if (!clips.length || allIn(subs, clips)) { emit(style, subs); return; }
      if (filled) emit(Object.assign({}, style, { stroke: undefined, "stroke-width": undefined, "stroke-dasharray": undefined }), cutFill(subs.filter(function (s) { return s.closed || s.pts.length > 2; }), clips));
      if (stroked) emit(Object.assign({}, style, { fill: "none" }), cutLines(subs, clips));
    };
    var pattern = function (pat, region, clips) {
      var g = function (a) { return parseFloat(pat.getAttribute(a)) || 0; }, w = g("width"), h = g("height");
      var m = matrixOf(pat.getAttribute("patternTransform")), m0 = [1, 0, 0, 1, g("x"), g("y")];
      m = [m[0], m[1], m[2], m[3], m[0] * m0[4] + m[2] * m0[5] + m[4], m[1] * m0[4] + m[3] * m0[5] + m[5]];
      var det = m[0] * m[3] - m[1] * m[2], inv = [m[3] / det, -m[1] / det, -m[2] / det, m[0] / det, (m[2] * m[5] - m[3] * m[4]) / det, (m[1] * m[4] - m[0] * m[5]) / det];
      var rb = boxOf(region.pts.map(function (p) { return apply(inv, p); })), kids = [];
      Array.prototype.forEach.call(pat.children, function (n) { var s = geometry(n); if (s.length) kids.push({ style: styleOf(n), subs: s }); });
      var all = clips.concat([region]), rbox = region.box;
      for (var j = Math.floor(rb[1] / h); j * h < rb[3]; j++) for (var i = Math.floor(rb[0] / w); i * w < rb[2]; i++) {
        var tile = clipOf([[i * w, j * h], [(i + 1) * w, j * h], [(i + 1) * w, (j + 1) * h], [i * w, (j + 1) * h]].map(function (p) { return apply(m, p); }));
        if (tile.box[0] > rbox[2] || tile.box[2] < rbox[0] || tile.box[1] > rbox[3] || tile.box[3] < rbox[1]) continue;
        kids.forEach(function (k) {
          var subs = k.subs.map(function (s) { return { pts: s.pts.map(function (p) { return apply(m, [p[0] + i * w, p[1] + j * h]); }), closed: s.closed }; });
          shape(Object.assign({ fill: "#000" }, k.style), subs, all.concat([tile]));
        });
      }
    };
    var walk = function (el, clips) {
      Array.prototype.forEach.call(el.children, function (n) {
        var tag = n.localName;
        if (tag === "defs" || tag === "clipPath" || tag === "pattern") return;
        var cp = ref(n.getAttribute("clip-path")), cl = clips;
        if (cp) { var cs = geometry(cp.children[0] || cp)[0]; if (cs) cl = clips.concat([clipOf(cs.pts)]); }
        if (tag === "g") { walk(n, cl); return; }
        var subs = geometry(n);
        if (!subs.length) return;
        var style = styleOf(n), pat = ref(style.fill);
        if (pat && pat.localName === "pattern") {
          subs.forEach(function (s) { if (s.pts.length > 2) pattern(pat, clipOf(s.pts), cl); });
          if (style.stroke && style.stroke !== "none") shape(Object.assign({}, style, { fill: "none" }), subs, cl);
          return;
        }
        shape(style, subs, cl);
      });
    };
    walk(root, []);
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="' + root.getAttribute("viewBox") + '" width="' + root.getAttribute("width") + '" height="' + root.getAttribute("height") + '">' +
      out.map(function (o) { return '<path d="' + o.d + '" ' + o.key + "/>"; }).join("") + "</svg>";
  }
  ST.assembly = {
    flatten: flatten,
    W: W,
    FS: FS,
    LEAD: LEAD,
    defs: defs,
    draw: draw,
    swatch: swatch,
    fit: fit,
    noRoom: noRoom,
    MIN: MIN,
    inch: inch,
    parseLen: parseLen,
    soft: soft,
    coreRange: coreRange,
    parseFrame: parseFrame
  };
})();
