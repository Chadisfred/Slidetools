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

  // What a chart holds: [{ type, series: [name] }] for each chart group in its plot area
  function describe(chartDoc) {
    var plot = chartDoc.getElementsByTagNameNS(NS_C, "plotArea")[0];
    if (!plot) return [];
    return R.kids(plot, NS_C).filter(function (el) { return /Chart$/.test(el.localName); }).map(function (g) {
      return {
        type: TYPE_NAMES[g.localName] || g.localName.replace(/Chart$/, ""),
        series: R.kids(g, NS_C, "ser").map(function (s) {
          var v = s.getElementsByTagNameNS(NS_C, "tx")[0];
          v = v && v.getElementsByTagNameNS(NS_C, "v")[0];
          return v ? v.textContent : "Series";
        })
      };
    });
  }
  function summary(groups) {
    return groups.map(function (g) { return g.type + " with " + g.series.length + " series"; }).join(" and ") || "no series";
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

  ST.chartCore = { NS_C: NS_C, chartsIn: chartsIn, describe: describe, testRebuild: testRebuild };
})();
