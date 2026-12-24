/* The style list and its editor, shared by Text styles, Shape styles, Tables and Charts: one
   row per style, the editor under the style being edited (or above the list for a new one),
   and the same name box and Cancel, Save, Duplicate and Delete buttons in every tool. Each tool
   gives its own fields and says how to read them. */
(function () {
  "use strict";

  var ST = window.ST, $ = ST.$, esc = ST.esc;

  // o:
  //   lib, list(), set(list)  the tool's ST.library, its styles, and a way to replace them
  //   key        the style field the editor writes ("font" or "props")
  //   noun       such as "chart style", for "Reading chart styles..." and "Keep at least one chart style."
  //   ids        { list, form, name, cancel, save, dup, del, update } element ids. form (for a new
  //              style above the list), dup (Duplicate) and update (Update all) are optional
  //   editorClass  optional class for the editor box, such as "chart-editor"
  //   placeholder  optional placeholder for the name box
  //   empty      optional note for an empty list
  //   keepOne    true when the last style can't be deleted
  //   full       message when lib.nextId() has no id left
  //   deleted    the second sentence of the Deleted toast, such as "Text keeps its look."
  //   repeat     the start of the Repeat label, such as "Apply chart style "
  //   apply(s)              applies a style to the selection
  //   row(s)                { summary, title, tile, editMin } for ST.ui.styleRow
  //   edited(s)             optional: true marks a style as edited since the last Update all
  //   fields(value, s, isNew)  the editor's own fields, as markup
  //   wire(root, s, isNew, draft)  optional: wires the fields once they're on the page
  //   read(s, isNew)        the edited value, or null after telling the user what is wrong
  //   saved(s, isNew, draft)  says what happened once a style is saved
  //   render()              redraws the whole tool; it calls this shell's render
  ST.styleEditor = function (o) {
    var ids = o.ids, editing = null, draft = null;
    var shell = {
      editing: function () { return editing; },
      draft: function () { return draft; },
      close: function () { editing = null; draft = null; },
      // A style that isn't in the list yet, shown above it. draft holds { value } and anything
      // the tool wants back in saved and wire, such as the shapes to link.
      openNew: function (d) { draft = d; editing = "new"; o.render(); focusName(); },
      // A style added to the list straight away and opened for editing
      add: function (s) { o.list().push(s); editing = s.id; o.render(); },
      render: render
    };

    function focusName() { var name = $(ids.name); if (name) name.focus(); }

    function markup(name, value, s, isNew) {
      return '<div class="style-editor' + (o.editorClass ? " " + o.editorClass : "") + '">' +
        '<label class="field">Style name<input type="text" id="' + ids.name + '" maxlength="32" value="' + esc(name) + '"' +
          (o.placeholder ? ' placeholder="' + esc(o.placeholder) + '"' : "") + "></label>" +
        o.fields(value, s, isNew) +
        '<div class="btn-row"><button class="btn" id="' + ids.cancel + '">Cancel</button>' +
          '<button class="btn primary" id="' + ids.save + '">' + (isNew ? "Save style" : "Save changes") + "</button></div>" +
        (isNew ? "" : '<div class="btn-row">' + (ids.dup ? '<button class="btn small" id="' + ids.dup + '">Duplicate</button>' : "") +
          '<button class="btn small danger" id="' + ids.del + '">Delete style</button></div>') +
      "</div>";
    }

    function wire(root, s, isNew) {
      ST.ui.wireColours(root);
      if (o.wire) o.wire(root, s, isNew, draft);
      $(ids.cancel).addEventListener("click", function () { shell.close(); o.render(); });
      $(ids.save).addEventListener("click", function () { save(s, isNew); });
      $(ids.name).addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); save(s, isNew); } });
      if (isNew) return;
      if (ids.dup) $(ids.dup).addEventListener("click", function () { duplicate(s); });
      $(ids.del).addEventListener("click", function () { remove(s); });
    }

    function save(s, isNew) {
      var value = o.read(s, isNew);
      if (value === null) return;
      var name = $(ids.name).value.trim();
      if (!name) { ST.toast("Give the style a name.", true); focusName(); return; }
      var clash = o.list().filter(function (x) { return x !== s && x.name.toLowerCase() === name.toLowerCase(); })[0];
      if (clash) { ST.toast("There's already a " + o.noun + " called " + clash.name + ".", true); focusName(); return; }
      if (isNew) {
        var id = o.lib.nextId();
        if (!id) { ST.toast(o.full, true); return; }
        var made = { id: id, name: name, applied: ST.deepCopy(value) }, d = draft;
        made[o.key] = value;
        o.list().push(made);
        shell.close();
        o.lib.save().then(function () { o.saved(made, true, d); });
        return;
      }
      s.name = name; s[o.key] = value;
      shell.close();
      o.lib.save();
      o.saved(s, false, null);
    }

    function duplicate(s) {
      var copy = ST.deepCopy(s);
      copy.id = o.lib.nextId();
      if (!copy.id) { ST.toast(o.full, true); return; }
      copy.name = (s.name + " copy").slice(0, 32);
      if ("applied" in s) copy.applied = null;
      o.list().push(copy); editing = copy.id;
      o.lib.save();
    }

    function remove(s) {
      if (o.keepOne && o.list().length === 1) { ST.toast("Keep at least one " + o.noun + ".", true); return; }
      o.set(o.list().filter(function (x) { return x !== s; }));
      shell.close();
      o.lib.save();
      ST.toast("Deleted " + s.name + ". " + o.deleted);
    }

    function apply(s) {
      var sid = s.id;
      ST.setRepeat(o.repeat + s.name, function () { var cur = o.lib.byId(sid); if (cur) o.apply(cur); else ST.toast(s.name + " was deleted, so it can't be repeated.", true); });
      o.apply(s);
    }

    // Draws the new style form and the list. Returns false while the styles are still being read.
    function render() {
      var list = $(ids.list), form = ids.form ? $(ids.form) : null;
      if (!list) return false;
      if (form) {
        form.innerHTML = "";
        if (editing === "new") { form.innerHTML = markup("", draft.value, null, true); wire(form, null, true); }
      }
      list.innerHTML = "";
      if (!o.lib.loaded && ST.inOffice) { list.innerHTML = '<div class="muted-note">Reading ' + o.noun + "s from this presentation.</div>"; return false; }
      var styles = o.list();
      if (!styles.length && o.empty && editing !== "new") list.innerHTML = '<div class="muted-note">' + o.empty + "</div>";
      styles.forEach(function (s) {
        var r = o.row(s);
        ST.ui.styleRow(list, { name: s.name, summary: r.summary, title: r.title, tile: r.tile, editMin: r.editMin,
          edited: o.edited ? o.edited(s) : false,
          onApply: function () { apply(s); },
          onEdit: function () { if (editing === s.id) shell.close(); else { editing = s.id; draft = null; } o.render(); } });
        if (editing === s.id) {
          var holder = document.createElement("div");
          holder.innerHTML = markup(s.name, s[o.key], s, false);
          list.appendChild(holder);
          wire(holder, s, false);
        }
      });
      if (ids.update && o.edited) {
        var n = styles.filter(o.edited).length;
        $(ids.update).textContent = n ? "Update all (" + n + " edited)" : "Update all";
      }
      return true;
    }

    return shell;
  };
})();
