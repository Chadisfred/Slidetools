/* Starts the panel once every tool file has registered itself. Office is told the add-in is
   ready first thing, so a slow build can't run past the time Office allows at launch. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$;
  var built = false, officeInfo = null, started = false;
  function startOnce(info) {
    officeInfo = info;
    if (!built || started) return; // runs after the build when Office is ready first
    started = true; start(info);
  }
  if (window.Office && Office.onReady) Office.onReady(function (info) { startOnce(info || { host: null }); });

  // The live ruler under the title: the selection's size in inches and in steps of g, over
  // tick marks spaced at g. The pill stays as a hidden text copy for anything that reads it.
  // The numbers count from the last reading to the new one, so a resize is seen as well as read.
  var shown = "", reading = [], counting = 0, NUM = /\d+(?:\.\d+)?/g;
  function count(ruler) {
    var was = reading, now = reading = (ruler.textContent.match(NUM) || []).map(Number);
    cancelAnimationFrame(counting);
    ruler.removeAttribute("aria-busy");
    if (!now.length || was.length !== now.length || matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    var texts = [], walk = document.createTreeWalker(ruler, NodeFilter.SHOW_TEXT), t0 = performance.now();
    while (walk.nextNode()) texts.push([walk.currentNode, walk.currentNode.data]);
    ruler.setAttribute("aria-busy", "true"); // a screen reader waits for the final numbers
    (function step(t) {
      var k = Math.min(1, Math.max(0, (t - t0) / 320)), e = 1 - Math.pow(1 - k, 3), i = 0;
      texts.forEach(function (p) {
        p[0].data = p[1].replace(NUM, function (s) { var v = was[i] + (now[i] - was[i]) * e; i++; return k === 1 ? s : v.toFixed((s.split(".")[1] || "").length); });
      });
      if (k < 1) counting = requestAnimationFrame(step); else ruler.removeAttribute("aria-busy");
    })(t0);
  }
  function setPill() {
    var pill = $("selPill"), ruler = $("ruler"), sel = ST.selection, text, html;
    var g = 0; try { g = ST.calculate().spacing || 0; } catch (e) { g = 0; }
    var gx = function (inches) { return g > 0 ? ST.gText(inches) : ""; };
    if (!ST.inOffice) { text = "Preview mode"; html = '<span class="ruler-note">Preview mode. Open the panel in PowerPoint to measure shapes.</span>'; }
    else if (!sel.count) { text = "Nothing selected"; html = '<span class="ruler-note">Select a shape to measure it</span>'; }
    else if (sel.count === 1) {
      text = "1 shape  " + ST.nice(sel.w) + " x " + ST.nice(sel.h) + " in";
      // With plain numbers in g, the g values are the large ones and inches go to the tooltip
      html = ST.lengthOpts() ? '<span class="ruler-in" title="' + ST.nice(sel.w) + " \u00d7 " + ST.nice(sel.h) + ' in"><b>' + gx(sel.w) + '</b> \u00d7 <b>' + gx(sel.h) + "</b></span>"
        : '<span class="ruler-in"><b>' + ST.nice(sel.w) + '</b> \u00d7 <b>' + ST.nice(sel.h) + '</b> in</span>' + (g > 0 ? '<span class="ruler-g">' + gx(sel.w) + " \u00d7 " + gx(sel.h) + "</span>" : "");
    } else { text = sel.count + " shapes selected"; html = '<span class="ruler-in"><b>' + sel.count + '</b> shapes selected</span>'; }
    pill.textContent = text; pill.className = "pill" + (sel.count ? " on" : "");
    if (ruler) {
      if (html !== shown) { shown = html; ruler.innerHTML = html; count(ruler); }
      ruler.style.setProperty("--tick", Math.max(6, Math.min(24, (g || 0.42) * 24)) + "px");
      ruler.setAttribute("aria-label", text);
    }
  }
  // Follows PowerPoint's dark themes when Office tells us the colours.
  function applyTheme() {
    var dark = false;
    try {
      var bg = Office.context.officeTheme && Office.context.officeTheme.bodyBackgroundColor;
      if (bg) {
        var hex = bg.replace("#", "");
        var r = parseInt(hex.substr(0, 2), 16), g = parseInt(hex.substr(2, 2), 16), b = parseInt(hex.substr(4, 2), 16);
        dark = (0.299 * r + 0.587 * g + 0.114 * b) < 128;
      }
    } catch (e) { dark = false; }
    if (/[?&]theme=dark/.test(location.search)) dark = true; // for previewing in a browser
    document.documentElement.setAttribute("data-theme", dark ? "dark" : "light");
  }

  function start(info) {
    ST.inOffice = !!(info && info.host === Office.HostType.PowerPoint);
    var banner = $("banner");
    if (!ST.inOffice) {
      banner.hidden = false;
      banner.textContent = "Preview mode. The calculator works here, and the slide buttons work once this panel is opened from PowerPoint.";
    } else if (!ST.supports("1.5")) {
      banner.hidden = false;
      banner.textContent = "This version of PowerPoint is too old for the slide buttons. Update Office to use Draw, Fit and Resize.";
    } else {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, ST.refreshSelection);
      ST.refreshSelection();
    }
    applyTheme();
    setPill();
    ST.changed();
    ST.emit("ready");
  }

  ST.loadState();
  // The full change runs once, when Office is ready (start). Until then only the grid is worked out, before the tools are built
  // because some of them read it as they open.
  try { ST.calculate(); } catch (e) { if (window.console) console.error(e); }
  try { ST.buildPanels(); } catch (e) { if (window.console) console.error(e); }
  ST.on("selection", setPill);
  ST.on("change", setPill); // a new grid spacing changes the g readout and the ticks
  applyTheme();
  built = true;
  if (!(window.Office && Office.onReady)) startOnce(null);
  else if (officeInfo) startOnce(officeInfo);

  // Exposed for testing only
  window.__slideTools = { evaluate: ST.evaluate, grid: function () { return ST.grid; }, ST: ST };
})();
