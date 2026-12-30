/* Email Notes: saves a private note on the open email, inside your own mailbox.
   This page does not send note text to any website. */
(function () {
  "use strict";
  var CATEGORY = "Has Note";
  var LIMIT = 2400; // Outlook allows 2,500 characters in total per email
  var $ = function (id) { return document.getElementById(id); };
  var current = null;   // { id, subject, props, saved, edited }
  var turn = 0;         // increases on every email switch, so late replies are ignored
  var busy = false;
  var drafts = {};      // unsaved text, kept only while the panel is open

  function size(text) { return JSON.stringify({ note: text, edited: new Date().toISOString() }).length; }
  function status(text) { $("status").textContent = text; }
  function dirty() { return !!current && $("note").value !== current.saved; }

  function refresh() {
    var used = size($("note").value);
    $("count").textContent = used > LIMIT
      ? "Too long by about " + (used - LIMIT) + " characters"
      : "About " + (LIMIT - used) + " characters left";
    $("edited").textContent = current && current.edited
      ? "Last saved " + new Date(current.edited).toLocaleString([], { dateStyle: "medium", timeStyle: "short" }) : "";
    $("save").disabled = busy || !dirty() || used > LIMIT;
    $("remove").disabled = busy || !current || !current.saved;
    $("stamp").disabled = busy || !current;
    $("note").disabled = busy || !current;
    var names = Object.keys(drafts).map(function (k) { return "\u201c" + drafts[k].subject + "\u201d"; });
    $("drafts").hidden = !names.length;
    $("drafts").textContent = names.length
      ? "Unsaved note on " + names.join(", ") + ". Go back to that email to save it before closing this panel." : "";
  }

  function load() {
    if (dirty()) drafts[current.id] = { text: $("note").value, subject: current.subject };
    var mine = ++turn;
    current = null;
    busy = false;
    $("note").value = "";
    $("catwarn").hidden = true;
    status("");
    var item = Office.context.mailbox.item;
    var ok = !!(item && item.itemId);
    $("panel").hidden = !ok;
    $("empty").hidden = ok;
    refresh();
    if (!ok) return;

    var id = item.itemId;
    var subject = item.subject || "(no subject)";
    $("subject").textContent = subject;
    $("from").textContent = item.from ? "From " + (item.from.displayName || item.from.emailAddress) : "";
    status("Loading\u2026");
    item.loadCustomPropertiesAsync(function (r) {
      if (mine !== turn) return;
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        status("Couldn\u2019t load the note: " + r.error.message + " Click another email, then come back.");
        return;
      }
      current = { id: id, subject: subject, props: r.value, saved: r.value.get("note") || "", edited: r.value.get("edited") || "" };
      $("note").value = current.saved;
      status("");
      if (drafts[id]) {
        $("note").value = drafts[id].text;
        delete drafts[id];
        if (dirty()) status("Your unsaved text is back. Save it to keep it.");
      }
      refresh();
    });
  }

  function mark(item, on, mine) {
    if (!item.categories) return;
    item.categories[on ? "addAsync" : "removeAsync"]([CATEGORY], function (r) {
      if (mine !== turn || r.status === Office.AsyncResultStatus.Succeeded) return;
      $("catwarn").textContent = on
        ? "The note is saved, but the \u201c" + CATEGORY + "\u201d label wasn\u2019t added. Make a category with exactly that name in Outlook, then save the note again."
        : "The note is deleted, but the \u201c" + CATEGORY + "\u201d label couldn\u2019t be removed. You can clear it with Categorize.";
      $("catwarn").hidden = false;
    });
  }

  function store(text) {
    var item = Office.context.mailbox.item;
    // Never write to an email other than the one whose note is on screen.
    if (busy || !current || !item || item.itemId !== current.id) return;
    var mine = turn, target = current, before = { note: target.saved, edited: target.edited };
    var edited = text ? new Date().toISOString() : "";
    if (text) { target.props.set("note", text); target.props.set("edited", edited); }
    else { target.props.remove("note"); target.props.remove("edited"); }
    busy = true;
    $("catwarn").hidden = true;
    status("Saving\u2026");
    refresh();
    target.props.saveAsync(function (r) {
      var good = r.status === Office.AsyncResultStatus.Succeeded;
      if (good) {
        target.saved = text;
        target.edited = edited;
        if (drafts[target.id] && drafts[target.id].text === text) delete drafts[target.id];
      } else if (before.note) {
        target.props.set("note", before.note); target.props.set("edited", before.edited);
      } else {
        target.props.remove("note"); target.props.remove("edited");
      }
      if (mine !== turn) { refresh(); return; }
      busy = false;
      if (good) {
        $("note").value = text;
        status(text ? "Saved" : "Note deleted");
        mark(item, !!text, mine);
      } else {
        status("Not saved: " + r.error.message + " Your text is still here, so try again.");
      }
      refresh();
    });
  }

  function save() {
    var text = $("note").value;
    if (!$("save").disabled) store(text.trim() ? text : "");
  }

  Office.onReady(function () {
    if (!Office.context || !Office.context.mailbox) {
      $("empty").textContent = "The page is online. Open it from the Email Notes button in Outlook to use it.";
      return;
    }
    $("save").onclick = save;
    $("remove").onclick = function () {
      if ($("remove").dataset.sure) { delete $("remove").dataset.sure; $("remove").textContent = "Delete note"; store(""); return; }
      $("remove").dataset.sure = "1";
      $("remove").textContent = "Click again to delete";
    };
    $("remove").onblur = function () { delete this.dataset.sure; this.textContent = "Delete note"; };
    $("stamp").onclick = function () {
      var n = $("note"), t = new Date().toLocaleDateString() + ": ";
      n.value += (n.value && !/\n$/.test(n.value) ? "\n" : "") + t;
      n.focus(); n.setSelectionRange(n.value.length, n.value.length);
      refresh();
    };
    $("note").oninput = function () { status(""); refresh(); };
    $("note").onkeydown = function (e) { if ((e.ctrlKey || e.metaKey) && e.key === "Enter") save(); };
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, load);
    load();
  });
})();
