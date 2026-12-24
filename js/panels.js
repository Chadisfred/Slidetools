/* Panel framework: builds a panel for each registered tool, with detail levels, folding,
   drag to reorder, hiding and a saved arrangement.

   Two views:
   Launcher (default)  four groups of named tool buttons at the top. Clicking a tool opens it
                       and closes the others, except pinned tools, which stay open.
   Stacked             every tool in one scrolling list, each folded or unfolded. */
(function () {
  "use strict";

  var ST = window.ST;
  var LAYOUT_KEY = "slideToolsPanels";
  var LEVEL_NAMES = { 1: "Basic", 2: "More", 3: "Full" };

  var ICONS = {
    grip: '<svg viewBox="0 0 10 16" fill="currentColor"><circle cx="3" cy="3" r="1.3"/><circle cx="7" cy="3" r="1.3"/><circle cx="3" cy="8" r="1.3"/><circle cx="7" cy="8" r="1.3"/><circle cx="3" cy="13" r="1.3"/><circle cx="7" cy="13" r="1.3"/></svg>',
    chev: '<svg class="chev" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 6l4 4 4-4"/></svg>',
    more: '<svg viewBox="0 0 16 16" fill="currentColor"><circle cx="3.5" cy="8" r="1.4"/><circle cx="8" cy="8" r="1.4"/><circle cx="12.5" cy="8" r="1.4"/></svg>',
    check: '<svg viewBox="0 0 16 16" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 8.5l3 3 7-7"/></svg>',
    blank: '<svg viewBox="0 0 16 16" width="14" height="14"></svg>',
    close: '<svg class="close-x" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"><path d="M4.5 4.5l7 7M11.5 4.5l-7 7"/></svg>',
    pin: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"><path d="M6 2.5h4M7 2.5v4L4.5 9h7L9 6.5v-4M8 9v4.5"/></svg>'
  };
  // The launcher groups tools by job, with up to five in a group
  var GROUPS = [
    { id: "arrange", name: "Arrange", tools: ["resize", "snap", "arrange", "layout", "copies"] },
    { id: "style", name: "Style", tools: ["typography", "colours", "styles", "shapestyles", "corners"] },
    { id: "insert", name: "Insert", tools: ["elements", "images", "tables", "charts", "assembly"] },
    { id: "finish", name: "Finish", tools: ["animate", "match", "deckcheck"] }
  ];
  var DEFAULT_ORDER = GROUPS.reduce(function (all, g) { return all.concat(g.tools); }, []);
  var LAYOUT_VERSION = 3;
  // What a tool's launcher button is called, when that differs from its title.
  var SHORT = { styles: "Text styles", match: "Similar" };

  var layout = { order: [], levels: {}, folded: {}, hidden: {}, pinned: {}, open: "layout", stacked: false, noAutoOpen: false, v: LAYOUT_VERSION };
  var lastPick = 0; // when a launcher button was last clicked, so the selection doesn't override it
  var cards = {};
  var openMenu = null;

  function loadLayout() {
    var saved = null;
    try { saved = ST.readJson(localStorage.getItem(LAYOUT_KEY)); } catch (e) { saved = null; }
    if (saved) Object.keys(layout).forEach(function (k) { if (saved[k] !== undefined) layout[k] = saved[k]; });
    var ids = ST.tools.map(function (t) { return t.id; });
    // Arrangements saved before a change to the groups get the new order once.
    if (!saved || !(saved.v >= LAYOUT_VERSION)) { layout.order = defaultOrder(); layout.v = LAYOUT_VERSION; }
    if (layout.open && ids.indexOf(layout.open) < 0) layout.open = null;
    // Keep saved order, then add any tools that are new since last time.
    layout.order = layout.order.filter(function (id) { return ids.indexOf(id) >= 0; });
    defaultOrder().forEach(function (id) { if (layout.order.indexOf(id) < 0) layout.order.push(id); });
  }
  function saveLayout() {
    try { localStorage.setItem(LAYOUT_KEY, JSON.stringify(layout)); } catch (e) { /* storage unavailable */ }
  }
  function defaultOrder() {
    var ids = ST.tools.map(function (t) { return t.id; });
    return DEFAULT_ORDER.filter(function (id) { return ids.indexOf(id) >= 0; }).concat(ids.filter(function (id) { return DEFAULT_ORDER.indexOf(id) < 0; }));
  }
  function groupOf(id) { return GROUPS.filter(function (g) { return g.tools.indexOf(id) >= 0; }).concat(GROUPS[GROUPS.length - 1])[0].id; }
  function tool(id) { return ST.tools.filter(function (t) { return t.id === id; })[0]; }
  function levelsOf(t) { return t.levels || [1]; }
  function levelOf(t) {
    var lv = layout.levels[t.id], allowed = levelsOf(t);
    return allowed.indexOf(lv) >= 0 ? lv : (t.defaultLevel || allowed[0]);
  }

  // ---------- Building ----------
  function buildCard(t) {
    var card = document.createElement("section");
    card.className = "tool";
    card.setAttribute("data-tool", t.id);
    var single = levelsOf(t).length < 2;
    card.innerHTML =
      '<div class="tool-head">' +
        '<button class="grip" title="Drag to reorder" aria-label="Drag to reorder">' + ICONS.grip + '</button>' +
        '<span class="tool-icon">' + t.icon + '</span>' +
        '<button class="tool-title" title="Fold or unfold">' + t.title + '</button>' +
        (single ? "" : '<button class="level-btn" title="Show more or less detail"><span class="level-dots"></span><span class="level-name"></span></button>') +
        '<button class="icon-btn pin-btn" title="Pin: keep this tool open when you open another" aria-label="Pin this tool" aria-pressed="false">' + ICONS.pin + '</button>' +
        '<button class="icon-btn menu-btn" title="Panel options" aria-label="Panel options">' + ICONS.more + '</button>' +
        '<button class="icon-btn fold-btn" title="Fold or unfold" aria-label="Fold or unfold">' + ICONS.chev + ICONS.close + '</button>' +
      '</div>' +
      '<div class="tool-body"></div>';
    ST.$("stack").appendChild(card); // tools look up their boxes by id, so attach first
    card.querySelector(".tool-title").addEventListener("click", function () { toggleFold(t.id); });
    card.querySelector(".fold-btn").addEventListener("click", function () { toggleFold(t.id); });
    if (!single) card.querySelector(".level-btn").addEventListener("click", function () { cycleLevel(t.id); });
    card.querySelector(".menu-btn").addEventListener("click", function (e) { e.stopPropagation(); showToolMenu(t.id, e.currentTarget); });
    card.querySelector(".pin-btn").addEventListener("click", function () { togglePin(t.id); });
    wireDrag(card, card.querySelector(".grip"));
    cards[t.id] = card;
    return card;
  }

  // A tool's controls are built the first time it's shown, so a closed tool costs nothing at
  // startup. Handlers the tool adds for the selection run once, so it shows the current one.
  var built = {};
  function ensureBuilt(id) {
    var t = tool(id), card = cards[id];
    if (!t || !card || built[id]) return;
    built[id] = true;
    var body = card.querySelector(".tool-body"), mark = ST.handlerCount("selection");
    try {
      t.build(body, card);
    } catch (e) {
      if (window.console) console.error(e);
      body.insertAdjacentHTML("afterbegin", '<div class="muted-note">This tool couldn\'t start. Close and reopen the panel.</div>');
      return;
    }
    // A tool's i tip lives in its header, so it never covers the tool's first row. Tools
    // describe it as { what: "one line", steps: ["...", "..."] }.
    if (t.tip && !body.querySelector(".res-info")) {
      body.insertAdjacentHTML("afterbegin", '<span class="info res-info" tabindex="0" role="button" aria-label="What ' + t.title + ' does">' + ST.INFO_ICON +
        '<span class="tip" role="tooltip"><b class="tip-what"></b><ol class="tip-steps"></ol></span></span>');
      var tipBox = body.querySelector(".res-info .tip");
      tipBox.querySelector(".tip-what").textContent = t.tip.what;
      (t.tip.steps || []).forEach(function (step) { var li = document.createElement("li"); li.textContent = step; tipBox.querySelector(".tip-steps").appendChild(li); });
    }
    var info = body.querySelector(".res-info");
    if (info) {
      var head = card.querySelector(".tool-head");
      head.insertBefore(info, card.querySelector(".level-btn") || card.querySelector(".menu-btn"));
      info.addEventListener("click", function (e) { e.stopPropagation(); });
    }
    if (ST.inOffice && ST.selection.kind !== undefined) ST.handlersFrom("selection", mark).forEach(function (fn) { try { fn(); } catch (e) { if (window.console) console.error(e); } });
  }

  // In the launcher view a tool shows when it's the open one or pinned.
  function shown(id) {
    if (layout.hidden[id]) return false;
    return layout.stacked ? true : (layout.open === id || !!layout.pinned[id]);
  }
  function applyCard(t) {
    var card = cards[t.id], lv = levelOf(t);
    if (shown(t.id) && !(layout.stacked && layout.folded[t.id])) { ensureBuilt(t.id); ST.catchUp(t.id); }
    card.setAttribute("data-level", lv);
    card.classList.toggle("folded", layout.stacked && !!layout.folded[t.id]);
    // Played from code: a CSS animation starts again each time a tool is moved in the page
    var opens = card.hidden && shown(t.id) && !matchMedia("(prefers-reduced-motion: reduce)").matches;
    card.hidden = !shown(t.id);
    if (opens) card.animate([{ opacity: 0, transform: "translateY(8px)" }, {}], { duration: 300, easing: "cubic-bezier(0.22, 1, 0.36, 1)" });
    var pinned = !layout.stacked && !!layout.pinned[t.id];
    card.classList.toggle("pinned", pinned);
    var pin = card.querySelector(".pin-btn");
    pin.setAttribute("aria-pressed", String(pinned));
    var fold = card.querySelector(".fold-btn");
    fold.title = layout.stacked ? "Fold or unfold" : "Close " + t.title;
    fold.setAttribute("aria-label", fold.title);
    card.querySelector(".tool-title").title = layout.stacked ? "Fold or unfold" : "Close " + t.title;
    pin.title = pinned ? "Unpin: close this tool when you open another" : "Pin: keep this tool open when you open another";
    var btn = card.querySelector(".level-btn");
    if (btn) {
      var allowed = levelsOf(t);
      btn.querySelector(".level-name").textContent = LEVEL_NAMES[lv];
      btn.querySelector(".level-dots").innerHTML = allowed.map(function (l) {
        return '<i class="' + (allowed.indexOf(l) <= allowed.indexOf(lv) ? "on" : "") + '"></i>';
      }).join("");
      var next = allowed[(allowed.indexOf(lv) + 1) % allowed.length];
      btn.title = "Showing " + LEVEL_NAMES[lv] + ". Click for " + LEVEL_NAMES[next] + ".";
    }
  }

  // Display order: everything in saved order when stacked. In the launcher view, pinned
  // tools first, then the open one.
  function displayOrder() {
    if (layout.stacked) return layout.order.slice();
    var pinned = Object.keys(layout.pinned).filter(function (id) { return layout.pinned[id] && layout.order.indexOf(id) >= 0; });
    var rest = layout.order.filter(function (id) { return !layout.pinned[id]; });
    if (layout.open && !layout.pinned[layout.open]) { rest.splice(rest.indexOf(layout.open), 1); pinned.push(layout.open); }
    return pinned.concat(rest);
  }
  function applyAll() {
    var stack = ST.$("stack");
    document.body.classList.toggle("stacked", !!layout.stacked);
    var order = displayOrder().filter(function (id) { return cards[id]; });
    order.forEach(function (id, i) { if (stack.children[i] !== cards[id]) stack.insertBefore(cards[id], stack.children[i] || null); try { applyCard(tool(id)); } catch (e) { if (window.console) console.error(e); } });
    var anyTool = layout.order.some(function (id) { return !layout.hidden[id]; });
    var anyShown = layout.order.some(shown);
    var note = ST.$("emptyNote");
    note.hidden = anyShown;
    note.textContent = !anyTool ? "All tools are hidden. Use the button at the top right to show them." : "Pick a tool above to open it.";
    renderLauncher();
    ST.emit("layout");
  }

  // ---------- Launcher ----------
  // The buttons are built again only when the tools shown or their order changes. A selection,
  // group or pin change just updates the classes.
  var launcherKey = "", group = null, lastOpen = null;
  function renderLauncher() {
    var el = ST.$("launcher");
    if (!el) return;
    el.hidden = !!layout.stacked;
    if (layout.stacked) return;
    var ids = layout.order.filter(function (id) { return !layout.hidden[id]; });
    if (ids.join() !== launcherKey || !el.children.length) {
      launcherKey = ids.join();
      el.innerHTML = ST.ui.segHtml("launchTabs", GROUPS.map(function (g) { return [g.id, g.name]; })) +
        GROUPS.map(function (g) { return '<div class="launch-tools" data-group="' + g.id + '"></div>'; }).join("");
      ST.ui.onSeg(ST.$("launchTabs"), function (v) { group = v; renderLauncher(); });
      ids.forEach(function (id) {
        var t = tool(id), b = document.createElement("button");
        b.className = "launch-btn";
        b.setAttribute("aria-label", t.title);
        b.setAttribute("data-tool", id);
        b.title = t.title + (t.tip ? ". " + t.tip.what : "");
        b.innerHTML = '<span class="launch-icon">' + t.icon + '</span><span class="launch-name"></span>';
        b.querySelector(".launch-name").textContent = SHORT[id] || t.title;
        b.addEventListener("click", function () { lastPick = Date.now(); pick(id); });
        el.querySelector('[data-group="' + groupOf(id) + '"]').appendChild(b);
      });
    }
    // The group follows the open tool, until another group is picked
    if (layout.open !== lastOpen) { lastOpen = layout.open; if (lastOpen) group = groupOf(lastOpen); }
    var have = {};
    ids.forEach(function (id) { have[groupOf(id)] = true; });
    if (!have[group]) group = GROUPS.map(function (g) { return g.id; }).filter(function (g) { return have[g]; })[0];
    ST.ui.tabs(ST.$("launchTabs"), have, group);
    Array.prototype.forEach.call(el.querySelectorAll(".launch-tools"), function (box) { box.hidden = box.getAttribute("data-group") !== group; });
    Array.prototype.forEach.call(ST.$("launchTabs").children, function (b) { b.classList.toggle("suggest", !!suggested && !shown(suggested) && groupOf(suggested) === b.getAttribute("data-v")); });
    Array.prototype.forEach.call(el.querySelectorAll(".launch-btn"), function (b) {
      var id = b.getAttribute("data-tool");
      b.classList.toggle("on", layout.open === id);
      b.classList.toggle("pinned", !!layout.pinned[id]);
      b.classList.toggle("suggest", suggested === id);
      b.setAttribute("aria-pressed", String(shown(id)));
    });
  }
  function scrollToCard(id) {
    var card = cards[id];
    if (!card || card.hidden) return;
    var top = card.offsetTop - window.scrollY, bar = document.querySelector(".topbar").offsetHeight + 8; // the bar stays on top, and offsetTop leaves out the opening's shift
    if (top < bar || top > window.innerHeight - 80 - ST.$("recentActions").offsetHeight) window.scrollTo(0, Math.max(0, top + window.scrollY - bar));
  }
  // A launcher click: opens the tool, or closes it when it's already the open one.
  function pick(id) {
    if (layout.open === id) layout.open = null;
    else layout.open = id;
    saveLayout(); applyAll();
    if (layout.open) scrollToCard(id);
  }
  function togglePin(id) {
    if (layout.pinned[id]) {
      delete layout.pinned[id];
    } else {
      layout.pinned[id] = true;
      if (layout.open === id) layout.open = null; // it stays shown as a pinned tool
    }
    saveLayout(); applyAll();
  }
  // Opens a tool from code (the selection, or another tool's button). Returns true when shown.
  function openTool(id, auto) {
    var t = tool(id);
    if (!t || layout.hidden[id]) return false;
    if (layout.stacked) {
      if (auto) return false; // the stacked view never moves on its own
      layout.folded[id] = false;
    } else if (!layout.pinned[id]) {
      layout.open = id;
    }
    group = groupOf(id);
    saveLayout(); applyAll();
    scrollToCard(id);
    return true;
  }
  function closeTool(id) {
    if (layout.stacked) { layout.folded[id] = true; }
    else { delete layout.pinned[id]; if (layout.open === id) layout.open = null; }
    saveLayout(); applyAll();
  }

  // ---------- Following the selection ----------
  // A picture opens Images, a table opens Tables, a chart opens Charts, and a text cursor opens Typography.
  var FOLLOW = { picture: "images", table: "tables", chart: "charts", text: "typography" };
  var lastKind = null, suggested = null;
  function followSelection() {
    var kind = ST.selection.kind || "none";
    var id = FOLLOW[kind] || null;
    if (id && layout.hidden[id]) id = null;
    suggested = id;
    var changed = kind !== lastKind;
    lastKind = kind;
    if (changed && id && !layout.stacked && !layout.noAutoOpen && Date.now() - lastPick > 4000 && !shown(id)) { openTool(id, true); return; }
    renderLauncher();
  }

  // ---------- Actions ----------
  function toggleFold(id) {
    if (!layout.stacked) { closeTool(id); return; }
    layout.folded[id] = !layout.folded[id];
    saveLayout(); applyCard(tool(id)); ST.emit("layout");
  }
  function cycleLevel(id) {
    var t = tool(id), allowed = levelsOf(t);
    if (layout.stacked && layout.folded[id]) layout.folded[id] = false;
    else layout.levels[id] = allowed[(allowed.indexOf(levelOf(t)) + 1) % allowed.length];
    saveLayout(); applyCard(t); ST.emit("layout");
  }
  // The tools id moves among: all of them in the stacked view, its group in the launcher
  function peers(id) {
    return layout.order.filter(function (x) { return !layout.hidden[x] && (layout.stacked || groupOf(x) === groupOf(id)); });
  }
  function move(id, delta) {
    var visible = peers(id);
    var i = visible.indexOf(id), j = i + delta;
    if (j < 0 || j >= visible.length) return;
    var a = layout.order.indexOf(id), b = layout.order.indexOf(visible[j]);
    layout.order[a] = visible[j]; layout.order[b] = id;
    saveLayout(); applyAll();
  }
  function setHidden(id, hidden) {
    layout.hidden[id] = hidden;
    if (hidden) { delete layout.pinned[id]; if (layout.open === id) layout.open = null; }
    saveLayout(); applyAll();
  }
  function resetTool(id) {
    var t = tool(id);
    ST.resetKeys(Object.keys(t.defaults || {}));
    ST.emit("reset");
    ST.changed();
    ST.toast(t.title + " is back to its defaults.");
  }

  // ---------- Menus ----------
  function closeMenu() {
    if (openMenu) { openMenu.remove(); openMenu = null; }
  }
  function showMenu(anchor, items) {
    closeMenu();
    var menu = document.createElement("div");
    menu.className = "menu";
    items.forEach(function (it) {
      if (it === "sep") { menu.appendChild(Object.assign(document.createElement("div"), { className: "sep" })); return; }
      if (it.title) { menu.appendChild(Object.assign(document.createElement("div"), { className: "menu-title", textContent: it.title })); return; }
      var b = document.createElement("button");
      b.innerHTML = (it.checked === undefined ? "" : (it.checked ? ICONS.check : ICONS.blank)) + "<span></span>";
      b.querySelector("span").textContent = it.label;
      b.disabled = !!it.disabled;
      if (it.checked !== undefined) { b.setAttribute("role", "menuitemcheckbox"); b.setAttribute("aria-checked", String(!!it.checked)); }
      b.addEventListener("click", function (e) { e.stopPropagation(); closeMenu(); it.action(); });
      menu.appendChild(b);
    });
    document.body.appendChild(menu);
    var r = anchor.getBoundingClientRect();
    var left = Math.min(r.right - menu.offsetWidth, window.innerWidth - menu.offsetWidth - 8);
    var top = r.bottom + 4;
    if (top + menu.offsetHeight > window.innerHeight - 8) top = Math.max(8, r.top - menu.offsetHeight - 4);
    menu.style.left = Math.max(8, left) + "px";
    menu.style.top = top + "px";
    openMenu = menu;
  }
  function showToolMenu(id, anchor) {
    var visible = peers(id);
    var i = visible.indexOf(id), t = tool(id), word = layout.stacked ? ["Move up", "Move down"] : ["Move earlier", "Move later"];
    showMenu(anchor, [
      { label: "How to use " + t.title, action: function () { ST.openHelp(t.help || t.id); } },
      "sep",
      { label: word[0], disabled: i <= 0, action: function () { move(id, -1); } },
      { label: word[1], disabled: i >= visible.length - 1, action: function () { move(id, 1); } },
      "sep",
      { label: "Reset " + t.title + " to defaults", disabled: !Object.keys(t.defaults || {}).length, action: function () { resetTool(id); } },
      { label: "Hide " + t.title, action: function () { setHidden(id, true); ST.toast(t.title + " hidden. Use the gear button to show it again."); } }
    ]);
  }
  function showSettingsMenu(anchor) {
    var items = ST.update ? ST.update.menuItems().concat(["sep"]) : [];
    items.push({ title: "Show tools" });
    layout.order.forEach(function (id) {
      var t = tool(id);
      items.push({ label: t.title, checked: !layout.hidden[id], action: function () { setHidden(id, !layout.hidden[id]); } });
    });
    items.push("sep");
    items.push({ label: "Show all tools in one list", checked: !!layout.stacked, action: function () { layout.stacked = !layout.stacked; saveLayout(); applyAll(); } });
    items.push({ label: "Open tools with the selection", checked: !layout.noAutoOpen, action: function () { layout.noAutoOpen = !layout.noAutoOpen; saveLayout(); } });
    items.push({ label: "Plain numbers are steps of g", checked: !!ST.state.unitG, action: function () {
      ST.state.unitG = !ST.state.unitG; ST.save(); ST.changed();
      ST.toast(ST.state.unitG ? "Plain numbers now mean steps of g in Size, Position and Copies. Type in for inches." : "Plain numbers now mean inches.");
    } });
    items.push({ label: "Measure to the outline", checked: !!ST.state.edgeOutline, action: function () {
      ST.state.edgeOutline = !ST.state.edgeOutline; ST.save();
      ST.toast(ST.state.edgeOutline ? "Size, Snap, Position and Grid Fit now place the outside of each outline on the line." : "Size, Snap, Position and Grid Fit now place each shape's own edge on the line.");
    } });
    if (layout.stacked) {
      items.push({ label: "Unfold all", action: function () { layout.folded = {}; saveLayout(); applyAll(); } });
      items.push({ label: "Fold all", action: function () { layout.order.forEach(function (id) { layout.folded[id] = true; }); saveLayout(); applyAll(); } });
    } else {
      items.push({ label: "Unpin all", disabled: !Object.keys(layout.pinned).length, action: function () { layout.pinned = {}; saveLayout(); applyAll(); } });
    }
    items.push("sep");
    items.push({ label: "Share settings", action: function () { ST.openShare(); } });
    items.push({ label: "Keyboard shortcuts", action: function () { ST.shortcuts.show(); } });
    if (ST.chartCore) items.push({ label: "Test charts on this slide", action: function () { ST.chartCore.testRebuild(); } });
    items.push({ label: "Check this PowerPoint", action: function () { ST.selfcheck.show(); } });
    items.push({ label: "Ask before replacing a slide again", action: function () { ST.resetSwapConfirm(); ST.toast("Slide Tools will ask before cropping pictures or making copies."); } });
    items.push({ label: "Reset panel arrangement", action: function () {
      layout = { order: defaultOrder(), levels: {}, folded: {}, hidden: {}, pinned: {}, open: "layout", stacked: false, noAutoOpen: false, v: LAYOUT_VERSION };
      saveLayout(); applyAll(); ST.toast("Panel view, order, detail and pins are back to the defaults.");
    } });
    showMenu(anchor, items);
  }

  // ---------- Drag to reorder ----------
  function wireDrag(card, grip) {
    var scrollTimer = null, lastY = 0;
    // Listeners go on the window: moving the panel in the page would drop pointer capture.
    function onMove(e) {
      lastY = e.clientY;
      reposition(lastY);
      clearInterval(scrollTimer);
      if (lastY < 50 || lastY > window.innerHeight - 30) {
        scrollTimer = setInterval(function () { window.scrollBy(0, lastY < 50 ? -8 : 8); reposition(lastY); }, 30);
      }
    }
    function reposition(y) {
      var stack = ST.$("stack");
      var others = Array.prototype.filter.call(stack.children, function (c) { return c !== card && !c.hidden; });
      var before = null;
      for (var i = 0; i < others.length; i++) {
        var r = others[i].getBoundingClientRect();
        if (y < r.top + r.height / 2) { before = others[i]; break; }
      }
      if (before ? card.nextElementSibling !== before : stack.lastElementChild !== card) {
        stack.insertBefore(card, before);
      }
    }
    function onEnd() {
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("pointerup", onEnd);
      window.removeEventListener("pointercancel", onEnd);
      clearInterval(scrollTimer);
      card.classList.remove("dragging");
      var dom = Array.prototype.map.call(ST.$("stack").children, function (c) { return c.getAttribute("data-tool"); });
      if (layout.stacked) layout.order = dom;
      else {
        // Pinned tools keep their own order, so the buttons in the groups stay where they are
        var was = layout.pinned;
        layout.pinned = {};
        dom.forEach(function (id) { if (was[id]) layout.pinned[id] = true; });
      }
      saveLayout(); applyAll();
    }
    grip.addEventListener("pointerdown", function (e) {
      if (e.button !== 0) return;
      e.preventDefault();
      closeMenu();
      card.classList.add("dragging");
      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onEnd);
      window.addEventListener("pointercancel", onEnd);
    });
  }

  // ---------- Info tips ----------
  // Tips are positioned against the whole panel, so a folded or short tool can't clip them.
  // They open below the i icon, or above it when there isn't room.
  function placeTip(info) {
    var tip = info.querySelector(".tip");
    if (!tip) return;
    tip.style.display = "block";
    var r = info.getBoundingClientRect(), w = tip.offsetWidth, h = tip.offsetHeight, gap = 2, margin = 8;
    var left = Math.min(Math.max(margin, r.right - w), window.innerWidth - w - margin);
    var below = window.innerHeight - r.bottom - gap - margin, above = r.top - gap - margin;
    var top = h <= below || below >= above ? r.bottom + gap : Math.max(margin, r.top - gap - h);
    tip.style.left = left + "px";
    tip.style.top = top + "px";
    tip.style.maxHeight = Math.max(below, above, 120) + "px";
    tip.style.display = "";
  }
  function wireTips() {
    // Scrolling moves an open tip along. The listener is only attached while a tip is open.
    var current = null;
    function follow() { if (current && (current.matches(":hover") || current.matches(":focus"))) placeTip(current); else stop(); }
    function stop() { if (current) { current = null; window.removeEventListener("scroll", follow, true); } }
    var place = function (e) {
      var info = e.target.closest && e.target.closest(".info");
      if (!info) return;
      placeTip(info);
      if (!current) window.addEventListener("scroll", follow, true);
      current = info;
    };
    document.addEventListener("mouseover", place);
    document.addEventListener("focusin", place);
  }

  // ---------- Start ----------
  ST.buildPanels = function () {
    loadLayout();
    layout.order.forEach(function (id) { buildCard(tool(id)); });
    try { applyAll(); } catch (e) { if (window.console) console.error(e); }
    ST.$("settingsBtn").addEventListener("click", function (e) { e.stopPropagation(); showSettingsMenu(e.currentTarget); });
    ST.$("repeatBtn").addEventListener("click", function () { ST.runRepeat(); });
    document.addEventListener("click", function (e) { if (openMenu && !openMenu.contains(e.target)) closeMenu(); });
    document.addEventListener("keydown", function (e) { if (e.key === "Escape") closeMenu(); });
    window.addEventListener("resize", closeMenu);
    ST.on("selection", followSelection);
    wireTips();
  };
  ST.levelOf = function (id) { return levelOf(tool(id)); };
  ST.isOpen = function (id) { return shown(id) && !(layout.stacked && layout.folded[id]); };
  ST.openTool = function (id) { return openTool(id, false); };
  ST.ensureBuilt = ensureBuilt;
  ST.isBuilt = function (id) { return !!built[id]; };
  ST.pinTool = function (id) {
    if (layout.stacked || layout.pinned[id] || layout.hidden[id]) return;
    layout.pinned[id] = true;
    if (layout.open === id) layout.open = null;
    saveLayout(); applyAll();
  };
})();
