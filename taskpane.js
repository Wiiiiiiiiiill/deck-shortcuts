/* Deck Shortcuts - task pane UI: cheat sheet, search, settings, diagnostics. */
(function () {
  "use strict";

  var Defs = window.DeckActions;
  var Core = window.DeckCore;
  var platform = /Mac/i.test(navigator.platform || navigator.userAgent) ? "mac" : "win";
  var BUILD = document.documentElement.getAttribute("data-build") || "dev";

  // Any script error shows up in the panel instead of failing silently.
  window.addEventListener("error", function (e) {
    var el = document.getElementById("status");
    if (el) { el.textContent = "Panel error: " + (e.message || e) + " (build " + BUILD + ")"; el.className = "status error"; }
  });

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
      var title = g;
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
    add("KeyboardShortcuts 1.1", has("KeyboardShortcuts", "1.1") + " (key check)");
    add("Alignment mode", Core.state.mode);
    add("Panel build", BUILD);
    $("diag").innerHTML = rows.join("");
  }

  // ---- keyboard check (read-only) -------------------------------------------------

  function keyedActions() {
    return Defs.ACTIONS.filter(function (a) { return platform === "mac" ? a.mac : a.win; });
  }
  function keyOf(a) { return platform === "mac" ? a.mac : a.win; }
  function canCheckKeys() {
    try { return !!(Office.actions && Office.actions.getShortcuts) && Office.context.requirements.isSetSupported("KeyboardShortcuts", "1.1"); }
    catch (e) { return false; }
  }
  function errText(e) { return e ? ((e.code ? e.code + ": " : "") + (e.message || String(e))) : "unknown error"; }

  // PowerPoint doesn't always answer these calls; never wait more than `ms`.
  function withTimeout(promise, ms) {
    return new Promise(function (resolve, reject) {
      var t = setTimeout(function () { reject({ message: "PowerPoint didn't answer within " + ms / 1000 + " s" }); }, ms);
      Promise.resolve(promise).then(function (v) { clearTimeout(t); resolve(v); }, function (e) { clearTimeout(t); reject(e); });
    });
  }

  // Same key regardless of modifier order, case or spelling (Cmd/Command, Option/Alt).
  function norm(key) {
    if (!key) return "";
    var p = Defs.parseKey(String(key));
    var alias = { cmd: "command", option: "alt", control: "ctrl" };
    var mods = p.mods.map(function (m) { m = m.toLowerCase(); return alias[m] || m; }).sort();
    return mods.join("+") + "|" + p.key.toLowerCase();
  }

  // What PowerPoint has registered right now, compared with the add-in's keys.
  function registered() {
    return withTimeout(Office.actions.getShortcuts(), 5000).then(function (map) {
      map = map || {};
      var want = keyedActions();
      var res = { map: map, total: want.length, ok: [], missing: [], different: [] };
      want.forEach(function (a) {
        var got = map[a.id];
        if (!got) res.missing.push(a);
        else if (norm(got) !== norm(keyOf(a))) res.different.push({ a: a, got: got });
        else res.ok.push(a);
      });
      return res;
    });
  }

  function summarize() {
    if (!canCheckKeys()) {
      $("keys-summary").textContent = NO_CHECK;
      return Promise.resolve(null);
    }
    return registered().then(function (r) {
      var active = r.ok.length + r.different.length;
      $("keys-summary").textContent = active + " of " + r.total + " keys are active.";
      if (active < r.total) {
        setStatus({ text: (r.total - active) + " keyboard shortcut(s) aren't active. See Diagnostics → Check keys.", level: "warn" });
        $("diag-box").open = true;
        diagnostics();
      }
      return r;
    }, function (e) {
      $("keys-summary").textContent = "Couldn't read the keys from PowerPoint: " + errText(e);
      return null;
    });
  }

  var NO_CHECK = "This PowerPoint doesn't let add-ins read their keyboard shortcuts " +
    "(KeyboardShortcuts 1.1 isn't available), so the key check can't run here. The shortcuts themselves still work.";

  function showReport(lines, status) {
    var ta = $("keys-report");
    ta.value = lines.join("\n");
    ta.hidden = false;
    if (status) setStatus(status);
  }
  function header() {
    var version = (Office.context && Office.context.diagnostics && Office.context.diagnostics.version) || "?";
    return "Deck Shortcuts key check — PowerPoint " + version + " on " + platform + " (build " + BUILD + ")";
  }

  function label(a) { return a.label + "  " + Defs.display(keyOf(a), platform); }

  // Reads PowerPoint's key list and which keys clash; changes nothing.
  function checkKeys() {
    if (!canCheckKeys()) {
      showReport([header(), NO_CHECK], { text: "The key check can't run in this PowerPoint; your shortcuts still work.", level: "warn" });
      return Promise.resolve();
    }
    var btn = $("check-keys");
    btn.disabled = true;
    btn.textContent = "Checking…";
    var lines = [header()];
    var level = "ok", text = "";
    return registered().then(function (r) {
      var active = r.ok.length + r.different.length;
      lines.push("Active: " + active + " of " + r.total);
      if (r.missing.length) {
        lines.push("", "Not active (not registered, or given to PowerPoint in a clash prompt):");
        r.missing.forEach(function (a) { lines.push("  " + label(a)); });
      }
      if (r.different.length) {
        lines.push("", "Set to a different key than the add-in's:");
        r.different.forEach(function (d) { lines.push("  " + d.a.label + "  " + Defs.display(d.got, platform) + "  (add-in: " + Defs.display(keyOf(d.a), platform) + ")"); });
      }
      text = active === r.total
        ? "All " + r.total + " keys are active." + (r.different.length ? " Some use your own key; see Diagnostics." : "")
        : (r.total - active) + " key(s) aren't active; details in Diagnostics.";
      level = active === r.total ? "ok" : "warn";
      if (!Office.actions.areShortcutsInUse) return;
      var keys = keyedActions().map(keyOf);
      return withTimeout(Office.actions.areShortcutsInUse(keys), 5000).then(function (uses) {
        var clash = (uses || []).filter(function (u) { return u.inUse; });
        if (clash.length) {
          lines.push("", "Also used by PowerPoint or another add-in (PowerPoint asks once which one you want):");
          clash.forEach(function (u) {
            var a = keyedActions().find(function (x) { return norm(keyOf(x)) === norm(u.shortcut); });
            lines.push("  " + Defs.display(u.shortcut, platform) + (a ? "  " + a.label : ""));
          });
        }
      }, function (e) { lines.push("", "Clash check skipped: " + errText(e)); });
    }, function (e) {
      lines.push("Couldn't read the keys: " + errText(e));
      text = "Couldn't read the keys from PowerPoint; see Diagnostics.";
      level = "warn";
    }).catch(function (e) {
      lines.push("Check failed: " + errText(e));
      text = "The key check failed; see Diagnostics."; level = "warn";
    }).then(function () {
      $("keys-summary").textContent = lines[1] || "";
      showReport(lines, { text: text, level: level });
      btn.disabled = false;
      btn.textContent = "Check keys";
    });
  }

  // Drops any personal key choices so the add-in's own keys apply again.
  // (A null key means "use the key from the add-in's shortcut list".)
  function resetKeys() {
    if (!canCheckKeys() || !Office.actions.replaceShortcuts) {
      showReport([header(), NO_CHECK, "Reset isn't needed: without this feature PowerPoint can't store personal key choices either."],
        { text: "Nothing to reset in this PowerPoint; your shortcuts use the add-in's keys.", level: "ok" });
      return Promise.resolve();
    }
    var btn = $("reset-keys");
    btn.disabled = true;
    var map = {};
    keyedActions().forEach(function (a) { map[a.id] = null; });
    return withTimeout(Office.actions.replaceShortcuts(map), 8000).then(function () {
      setStatus({ text: "Keys reset to the add-in's defaults.", level: "ok" });
      return summarize();
    }, function (e) {
      setStatus({ text: "Couldn't reset the keys: " + errText(e), level: "warn" });
    }).then(function () { btn.disabled = false; });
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
    $("check-keys").addEventListener("click", checkKeys);
    $("reset-keys").addEventListener("click", resetKeys);
    $("keys-report").addEventListener("focus", function () { this.select(); });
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
    if (info && info.host) summarize();
  });

  wire();
})();
