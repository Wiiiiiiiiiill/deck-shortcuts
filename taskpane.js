/* Deck Shortcuts - task pane UI: cheat sheet, search, settings, diagnostics. */
(function () {
  "use strict";

  var Defs = window.DeckActions;
  var Core = window.DeckCore;
  var platform = /Mac/i.test(navigator.platform || navigator.userAgent) ? "mac" : "win";

  function $(id) { return document.getElementById(id); }

  function esc(s) { return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }

  function keysHtml(key) {
    if (!key) return '<span class="nokey">ribbon</span>';
    return Defs.chips(key, platform).map(function (c) { return "<kbd>" + esc(c) + "</kbd>"; })
      .join(platform === "mac" ? "" : '<span class="plus">+</span>');
  }

  function row(action) {
    var key = platform === "mac" ? action.mac : action.win;
    return '<button type="button" class="row" data-action="' + action.id + '" title="' + esc(action.desc) + '"' +
      ' data-search="' + esc((action.label + " " + action.group + " " + action.desc).toLowerCase()) + '">' +
      "<span>" + esc(action.label) + "</span>" +
      '<span class="keys">' + keysHtml(key) + "</span></button>";
  }

  function renderSheet() {
    var html = Defs.GROUPS.map(function (g) {
      var rows = Defs.ACTIONS.filter(function (a) { return a.group === g; }).map(row).join("");
      var title = g === "Extras" ? "Extras (not in Formato)" : g;
      return '<div class="group"><h2>' + esc(title) + "</h2>" + rows + "</div>";
    }).join("");
    if (platform === "mac") {
      html += '<div class="group builtin"><h2>Built into PowerPoint for Mac</h2>' +
        Defs.MAC_BUILT_IN.map(function (b) {
          return '<div class="row static" data-search="' + esc(b.label.toLowerCase()) + '"><span>' + esc(b.label) +
            '</span><span class="keys">' + keysHtml(b.mac) + "</span></div>";
        }).join("") + "</div>";
    }
    $("sheet").innerHTML = html;
    filter();
  }

  function filter() {
    var q = ($("search").value || "").trim().toLowerCase();
    document.querySelectorAll("#sheet .group").forEach(function (g) {
      var shown = 0;
      g.querySelectorAll(".row").forEach(function (r) {
        var hit = !q || r.dataset.search.indexOf(q) >= 0;
        r.hidden = !hit;
        if (hit) shown++;
      });
      g.hidden = shown === 0;
    });
  }

  function setStatus(msg) {
    var el = $("status");
    el.textContent = msg.text;
    el.className = "status " + (msg.level || "ok");
  }

  function renderMode() {
    document.querySelectorAll("[data-mode]").forEach(function (b) {
      b.setAttribute("aria-checked", String(b.dataset.mode === Core.state.mode));
    });
    $("mode-hint").textContent = Core.state.mode === "first"
      ? "The first shape you click stays put; the rest move to it. One shape lines up to the slide."
      : "PowerPoint's own rule: shapes line up to the outermost edge of the selection.";
  }

  function diagnostics() {
    var rows = [];
    function add(k, v) { rows.push("<dt>" + esc(k) + "</dt><dd>" + esc(v) + "</dd>"); }
    var req = Office.context && Office.context.requirements;
    function has(set, v) { try { return req.isSetSupported(set, v) ? "yes" : "no"; } catch (e) { return "?"; } }
    add("Platform", (Office.context && Office.context.platform) || "not in Office");
    add("Office version", (Office.context && Office.context.diagnostics && Office.context.diagnostics.version) || "?");
    add("PowerPointApi 1.5", has("PowerPointApi", "1.5") + " (selection)");
    add("PowerPointApi 1.8", has("PowerPointApi", "1.8") + " (groups, slide size)");
    add("PowerPointApi 1.10", has("PowerPointApi", "1.10") + " (placeholders)");
    add("SharedRuntime 1.1", has("SharedRuntime", "1.1") + " (shortcuts)");
    add("Alignment mode", Core.state.mode);
    $("diag").innerHTML = rows.join("");
  }

  function wire() {
    $("sheet").addEventListener("click", function (e) {
      var r = e.target.closest("[data-action]");
      if (r) Core.run(r.dataset.action);
    });
    document.querySelectorAll("[data-mode]").forEach(function (b) {
      b.addEventListener("click", function () { Core.setMode(b.dataset.mode); renderMode(); });
    });
    $("search").addEventListener("input", filter);
    document.querySelector(".diag").addEventListener("toggle", diagnostics);
    Core.onMessage(setStatus);
  }

  Office.onReady(function (info) {
    if (Office.context && Office.context.platform) {
      platform = Office.context.platform === Office.PlatformType.Mac ? "mac" : "win";
    }
    if (info && info.host && !Core.supports("1.5")) {
      setStatus({ text: "This PowerPoint is too old for Deck Shortcuts. Update to the latest Microsoft 365 version.", level: "error" });
    } else if (Core.state.last) {
      setStatus(Core.state.last);
    }
    renderSheet();
    renderMode();
  });

  wire();
})();
