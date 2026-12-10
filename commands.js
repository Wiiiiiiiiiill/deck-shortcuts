/*
 * Deck Shortcuts - the commands.
 *
 * Every action id in actions.js is registered with Office.actions.associate,
 * so the same function runs from its keyboard shortcut, its ribbon button and
 * the panel. Calls are queued so two fast key presses never overlap.
 */
(function (root) {
  "use strict";

  var Geo = root.DeckGeometry;
  var Defs = root.DeckActions;
  var SlideSize = root.DeckSlideSize;

  // ---- settings & messages -----------------------------------------------------

  var STORE = "deckShortcuts.";
  function load(key, fallback) {
    try { var v = root.localStorage.getItem(STORE + key); return v === null ? fallback : v; }
    catch (e) { return fallback; }
  }
  function save(key, value) {
    try { root.localStorage.setItem(STORE + key, value); } catch (e) { /* storage unavailable */ }
  }

  var listeners = [];
  var state = { mode: load("mode", "first"), last: null };

  function notify(text, level) {
    state.last = { text: text, level: level || "ok", time: new Date() };
    listeners.forEach(function (fn) { try { fn(state.last); } catch (e) {} });
  }
  function warn(text) { notify(text, "warn"); }

  function supports(version) {
    try { return Office.context.requirements.isSetSupported("PowerPointApi", version); }
    catch (e) { return false; }
  }

  function describeError(err) {
    if (!err) return "Something went wrong.";
    var code = err.code ? " (" + err.code + ")" : "";
    return (err.message || String(err)) + code;
  }

  function plural(n, word) { return n + " " + word + (n === 1 ? "" : "s"); }

  // ---- queue ---------------------------------------------------------------------
  var chain = Promise.resolve();
  function enqueue(fn) {
    var next = chain.then(fn, fn);
    chain = next.catch(function () {});
    return next;
  }

  // ---- PowerPoint helpers ------------------------------------------------------------

  var TEXT_TYPES = { GeometricShape: 1, TextBox: 1, Placeholder: 1, Callout: 1, Freeform: 1 };
  var GEOMETRY = "items/id,items/name,items/type,items/left,items/top,items/width,items/height";
  var TAG = {
    sticky: "DECKSHORTCUTS_STICKY", sticker: "DECKSHORTCUTS_STICKER", legend: "DECKSHORTCUTS_LEGEND",
    footnote: "DECKSHORTCUTS_FOOTNOTE", source: "DECKSHORTCUTS_SOURCE", hidden: "DECKSHORTCUTS_HIDDEN_PH"
  };
  var STICKERS = ["PRELIMINARY", "DRAFT", "CONFIDENTIAL", "FOR DISCUSSION", "ILLUSTRATIVE", "BACKUP"];
  var MARGIN_KEYS = ["leftMargin", "rightMargin", "topMargin", "bottomMargin"];
  var MARGIN_STEP = 72 / 2.54 * 0.1; // 0.1 cm in points

  function currentSlide(ctx) { return ctx.presentation.getSelectedSlides().getItemAt(0); }

  function toRect(s) {
    return { id: s.id, type: s.type, name: s.name, left: s.left, top: s.top, width: s.width, height: s.height };
  }

  async function readSelection(ctx) {
    var sel = ctx.presentation.getSelectedShapes();
    sel.load(GEOMETRY);
    await ctx.sync();
    return { items: sel.items, rects: sel.items.map(toRect) };
  }

  async function select(ctx, slide, ids) {
    if (!ids.length) return;
    slide.setSelectedShapes(ids);
    try { await ctx.sync(); } catch (e) { /* selection is a nicety */ }
  }

  function applyUpdates(ctx, items, updates) {
    var byId = {};
    items.forEach(function (s) { byId[s.id] = s; });
    updates.forEach(function (u) {
      var s = byId[u.id];
      if (!s) return;
      // Position first, then size: keeps "stretch left/top" exact.
      if (u.left !== undefined) s.left = u.left;
      if (u.top !== undefined) s.top = u.top;
      if (u.width !== undefined) s.width = u.width;
      if (u.height !== undefined) s.height = u.height;
    });
    return ctx.sync();
  }

  // Shapes (already loaded) that carry a tag.
  async function tagged(ctx, shapes, tag) {
    var tags = shapes.map(function (s) { var t = s.tags.getItemOrNullObject(tag); t.load("value"); return t; });
    await ctx.sync();
    return shapes.filter(function (_, i) { return !tags[i].isNullObject; });
  }

  async function slideShapes(ctx, slide, props) {
    var c = slide.shapes;
    c.load(props || GEOMETRY);
    await ctx.sync();
    return c.items;
  }

  async function allSlides(ctx, props) {
    var slides = ctx.presentation.slides;
    slides.load("items/id");
    await ctx.sync();
    var colls = slides.items.map(function (sl) { var c = sl.shapes; c.load(props || GEOMETRY); return c; });
    await ctx.sync();
    return colls.map(function (c, i) { return { slide: slides.items[i], shapes: c.items }; });
  }

  // Text frames of shapes; shapes without one are dropped.
  // Returns [{ shape, frame }] with `props` loaded on each frame.
  async function textFrames(ctx, shapes, props) {
    props = props || "wordWrap";
    var useNull = supports("1.10");
    var cands = useNull ? shapes : shapes.filter(function (s) { return TEXT_TYPES[s.type]; });
    var pairs = cands.map(function (s) {
      var f = useNull ? s.getTextFrameOrNullObject() : s.textFrame;
      f.load(props);
      return { shape: s, frame: f };
    });
    try {
      await ctx.sync();
      return pairs.filter(function (p) { return !p.frame.isNullObject; });
    } catch (e) {
      // One shape refused: retry one by one and keep the ones that work.
      var kept = [];
      for (var i = 0; i < cands.length; i++) {
        if (!TEXT_TYPES[cands[i].type]) continue;
        var f = cands[i].textFrame;
        f.load(props);
        try { await ctx.sync(); kept.push({ shape: cands[i], frame: f }); } catch (err) { /* no text frame */ }
      }
      return kept;
    }
  }

  // The selected text inside a text box, or null when shapes are selected.
  async function selectedText(ctx) {
    var tr = ctx.presentation.getSelectedTextRangeOrNullObject();
    tr.load("text,start,length");
    try { await ctx.sync(); } catch (e) { return null; }
    return tr.isNullObject ? null : tr;
  }

  function styleText(shape, o) {
    var tf = shape.textFrame;
    var m = o.margins || [0, 0, 0, 0];
    tf.leftMargin = m[0]; tf.rightMargin = m[1]; tf.topMargin = m[2]; tf.bottomMargin = m[3];
    if (o.wrap !== undefined) tf.wordWrap = o.wrap;
    if (o.autosize) tf.autoSizeSetting = o.autosize;
    if (o.valign) tf.verticalAlignment = o.valign;
    var font = tf.textRange.font;
    if (o.size) font.size = o.size;
    if (o.bold !== undefined) font.bold = o.bold;
    if (o.color) font.color = o.color;
    if (o.align) tf.textRange.paragraphFormat.horizontalAlignment = o.align;
  }

  // ---- layout commands (align, distribute, size, swap, stretch) ---------------------------

  function layout(label, compute) {
    return async function () {
      return PowerPoint.run(async function (ctx) {
        var s = await readSelection(ctx);
        if (!s.rects.length) return warn("Select one or more shapes first.");
        var slide = s.rects.length === 1 ? await SlideSize.get(ctx) : null;
        var res = compute(s.rects, { mode: state.mode, slide: slide });
        if (res.updates.length) await applyUpdates(ctx, s.items, res.updates);
        if (res.message) return warn(label + ": " + res.message);
        var how = res.kind === "slide" ? " to the slide"
          : res.kind === "first" ? " to the first-selected shape"
          : res.kind === "edge" ? " to the selection edge" : "";
        notify(label + how + " — " + plural(res.updates.length, "shape") + " changed.", "ok");
      });
    };
  }

  // ---- Insert --------------------------------------------------------------------------------

  async function insertTextbox() {
    return PowerPoint.run(async function (ctx) {
      var size = await SlideSize.get(ctx);
      var slide = currentSlide(ctx);
      var tb = slide.shapes.addTextBox("Text", Geo.textboxRect(size));
      tb.name = "Text box";
      styleText(tb, { wrap: true, autosize: "AutoSizeShapeToFitText", valign: "Top", align: "Left" });
      tb.load("id");
      await ctx.sync();
      await select(ctx, slide, [tb.id]);
      notify("Text box added in the middle of the slide.", "ok");
    });
  }

  async function insertLegend() {
    return PowerPoint.run(async function (ctx) {
      var slide = currentSlide(ctx);
      var sel = await readSelection(ctx);
      var color = null;
      var first = sel.items[0];
      if (first && TEXT_TYPES[first.type]) {
        var fill = first.fill;
        fill.load("type,foregroundColor");
        try { await ctx.sync(); if (fill.type === "Solid") color = fill.foregroundColor; } catch (e) { /* no fill */ }
      }
      var size = await SlideSize.get(ctx);
      var previous = await tagged(ctx, await slideShapes(ctx, slide), TAG.legend);
      var below = previous.length ? Math.max.apply(null, previous.map(function (s) { return s.top + s.height; })) : null;
      var r = Geo.legendRects(size, below);
      var sw = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, r.swatch);
      sw.name = "Legend swatch";
      sw.fill.setSolidColor(color || "#7F7F7F");
      sw.lineFormat.visible = false;
      var lb = slide.shapes.addTextBox("Legend", r.label);
      lb.name = "Legend label";
      styleText(lb, { wrap: false, autosize: "AutoSizeShapeToFitText", valign: "Middle", size: 10, align: "Left" });
      sw.load("id"); lb.load("id");
      await ctx.sync();
      if (supports("1.8")) {
        var g = slide.shapes.addGroup([sw.id, lb.id]);
        g.name = "Legend";
        g.tags.add(TAG.legend, "1");
        g.load("id");
        await ctx.sync();
        await select(ctx, slide, [g.id]);
      } else {
        sw.tags.add(TAG.legend, "1"); lb.tags.add(TAG.legend, "1");
        await ctx.sync();
        await select(ctx, slide, [lb.id]);
      }
      notify("Legend entry added" + (color ? " in the selected shape's colour." : "."), "ok");
    });
  }

  async function insertFootnote() {
    return PowerPoint.run(async function (ctx) {
      var slide = currentSlide(ctx);
      var tr = await selectedText(ctx);
      var size = await SlideSize.get(ctx);
      var boxes = await tagged(ctx, await slideShapes(ctx, slide), TAG.footnote);
      var box = boxes[0] || null;
      var boxRange = box ? box.textFrame.textRange : null;
      if (boxRange) boxRange.load("text");
      var full = null;
      if (tr) { full = tr.getParentTextFrame().textRange; full.load("text"); }
      await ctx.sync();

      var existing = boxRange ? boxRange.text : "";
      var n = Geo.nextFootnote(existing);
      var marked = false;
      if (tr && full) {
        var end = tr.length > 0 ? tr.start + tr.length : Geo.wordEnd(full.text, tr.start);
        if (end > 0) {
          var lastChar = full.getSubstring(end - 1, 1);
          lastChar.load("text");
          await ctx.sync();
          lastChar.text = lastChar.text + Geo.superscript(n);
          marked = true;
        }
      }

      var line = n + " Footnote";
      var target = box;
      if (box) {
        var sep = Geo.paragraphSep(existing);
        boxRange.text = existing.replace(/\s+$/, "") + (existing.trim() ? sep : "") + line;
      } else {
        target = slide.shapes.addTextBox(line, Geo.footnoteRect(size));
        target.name = "Footnotes";
        styleText(target, { wrap: true, autosize: "AutoSizeShapeToFitText", valign: "Bottom", size: 9, align: "Left" });
        target.tags.add(TAG.footnote, "1");
      }
      await ctx.sync();
      // Keep the block's bottom edge just above the source line as it grows.
      target.load("id,height");
      await ctx.sync();
      var lines = Geo.paragraphs(existing).filter(function (l) { return l.trim(); }).length + 1;
      var height = Math.max(target.height, lines * 11);
      target.top = Geo.footnoteRect(size, height).top;
      await ctx.sync();
      await select(ctx, slide, [target.id]);
      notify("Footnote " + n + " added" + (marked ? " after the word at the cursor." : " (no text cursor, so no marker in the text)."), "ok");
    });
  }

  async function insertSticker() {
    return PowerPoint.run(async function (ctx) {
      var slide = currentSlide(ctx);
      var size = await SlideSize.get(ctx);
      var sel = await readSelection(ctx);
      var stickers = await tagged(ctx, sel.items, TAG.sticker);
      if (stickers.length) {
        var ranges = stickers.map(function (s) { var r = s.textFrame.textRange; r.load("text"); return r; });
        await ctx.sync();
        var next = null;
        stickers.forEach(function (s, i) {
          var cur = STICKERS.indexOf(ranges[i].text.trim().toUpperCase());
          next = STICKERS[(cur + 1) % STICKERS.length];
          var w = Geo.stickerRect(size, next).width;
          ranges[i].text = next;
          s.left = s.left + s.width - w; // keep the right edge
          s.width = w;
        });
        await ctx.sync();
        return notify("Sticker changed to " + next + ".", "ok");
      }
      var text = STICKERS[0];
      var st = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, Geo.stickerRect(size, text));
      st.name = "Sticker";
      st.fill.clear();
      st.lineFormat.color = "#404040";
      st.lineFormat.weight = 1;
      st.textFrame.textRange.text = text;
      styleText(st, { margins: [4, 4, 1, 1], wrap: false, autosize: "AutoSizeNone", valign: "Middle", size: 10, bold: true, color: "#404040", align: "Center" });
      st.tags.add(TAG.sticker, "1");
      st.load("id");
      await ctx.sync();
      await select(ctx, slide, [st.id]);
      notify("Sticker added. Press again to cycle Draft, Confidential, For discussion...", "ok");
    });
  }

  async function insertSource() {
    return PowerPoint.run(async function (ctx) {
      var slide = currentSlide(ctx);
      var existing = await tagged(ctx, await slideShapes(ctx, slide), TAG.source);
      if (existing.length) {
        await select(ctx, slide, [existing[0].id]);
        return notify("This slide already has a source line; it's selected.", "ok");
      }
      var size = await SlideSize.get(ctx);
      var tb = slide.shapes.addTextBox("Source: ", Geo.sourceRect(size));
      tb.name = "Source";
      styleText(tb, { wrap: true, autosize: "AutoSizeShapeToFitText", valign: "Bottom", size: 9, align: "Left" });
      tb.tags.add(TAG.source, "1");
      tb.load("id");
      await ctx.sync();
      await select(ctx, slide, [tb.id]);
      notify("Source line added at the bottom left.", "ok");
    });
  }

  async function stickyNote() {
    return PowerPoint.run(async function (ctx) {
      var size = await SlideSize.get(ctx);
      var slide = currentSlide(ctx);
      var s = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, Geo.stickyRect(size));
      s.name = "Sticky note";
      s.fill.setSolidColor("#FFE97A");
      s.lineFormat.color = "#E0B800";
      s.lineFormat.weight = 0.75;
      s.textFrame.textRange.text = "Note: ";
      styleText(s, { margins: [6, 6, 4, 4], wrap: true, valign: "Top", size: 12, bold: false, color: "#1F1F1F", align: "Left" });
      s.tags.add(TAG.sticky, "1");
      s.load("id");
      await ctx.sync();
      await select(ctx, slide, [s.id]);
      notify("Sticky note added.", "ok");
    });
  }

  async function deleteStickies() {
    return PowerPoint.run(async function (ctx) {
      var slides = await allSlides(ctx, "items/id");
      var n = 0;
      for (var i = 0; i < slides.length; i++) {
        var found = await tagged(ctx, slides[i].shapes, TAG.sticky);
        found.forEach(function (s) { s.delete(); n++; });
      }
      await ctx.sync();
      notify(n ? "Deleted " + plural(n, "sticky note") + "." : "No sticky notes found.", "ok");
    });
  }

  // ---- Arrange ---------------------------------------------------------------------------------

  async function selectSimilar() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      if (!sel.items.length) return warn("Select a shape first; similar shapes on the slide get selected.");
      var slide = currentSlide(ctx);
      var shapes = await slideShapes(ctx, slide);
      var fills = {};
      async function readFills(list) {
        var loaded = list.filter(function (s) { return TEXT_TYPES[s.type]; }).map(function (s) {
          var f = s.fill; f.load("type,foregroundColor"); return { id: s.id, f: f };
        });
        try {
          await ctx.sync();
          loaded.forEach(function (x) { fills[x.id] = x.f.type + ":" + (x.f.type === "Solid" ? String(x.f.foregroundColor).toUpperCase() : ""); });
        } catch (e) {
          for (var i = 0; i < list.length; i++) {
            if (!TEXT_TYPES[list[i].type]) continue;
            var f = list[i].fill; f.load("type,foregroundColor");
            try { await ctx.sync(); fills[list[i].id] = f.type + ":" + (f.type === "Solid" ? String(f.foregroundColor).toUpperCase() : ""); } catch (err) {}
          }
        }
      }
      await readFills(shapes);
      function sig(s) {
        return s.type + "|" + (fills[s.id] !== undefined ? fills[s.id] : Math.round(s.width) + "x" + Math.round(s.height));
      }
      var bySlideId = {};
      shapes.forEach(function (s) { bySlideId[s.id] = s; });
      var wanted = {};
      sel.rects.forEach(function (r) { var s = bySlideId[r.id]; if (s) wanted[sig(s)] = 1; });
      var ids = shapes.filter(function (s) { return wanted[sig(s)]; }).map(function (s) { return s.id; });
      await select(ctx, slide, ids);
      notify("Selected " + plural(ids.length, "similar shape") + ".", "ok");
    });
  }

  var copiedPositions = null;
  try { copiedPositions = JSON.parse(load("positions", "null")); } catch (e) { copiedPositions = null; }

  async function copyPosition() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      if (!sel.rects.length) return warn("Select the shape(s) whose position you want to copy.");
      copiedPositions = sel.rects.map(function (r) { return { left: r.left, top: r.top }; });
      save("positions", JSON.stringify(copiedPositions));
      notify("Copied the position of " + plural(sel.rects.length, "shape") + ".", "ok");
    });
  }

  async function pastePosition() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      var res = Geo.pastePositions(copiedPositions, sel.rects);
      if (res.message) return warn(res.message);
      await applyUpdates(ctx, sel.items, res.updates);
      notify("Pasted the position to " + plural(sel.rects.length, "shape") + ".", "ok");
    });
  }

  function groupBy(axis) {
    var word = axis === "rows" ? "row" : "column";
    return async function () {
      if (!supports("1.8")) return warn("Grouping needs PowerPoint 16.96 or later.");
      return PowerPoint.run(async function (ctx) {
        var sel = await readSelection(ctx);
        if (sel.rects.length < 2) return warn("Select the shapes to group into " + word + "s.");
        var clusters = Geo.clusters(sel.rects, axis);
        if (!clusters.length) return warn("No shapes line up into " + word + "s. Align them first.");
        var slide = currentSlide(ctx);
        var groups = clusters.map(function (ids) { var g = slide.shapes.addGroup(ids); g.load("id"); return g; });
        await ctx.sync();
        var inGroup = {};
        clusters.forEach(function (c) { c.forEach(function (id) { inGroup[id] = 1; }); });
        var ids = groups.map(function (g) { return g.id; })
          .concat(sel.rects.filter(function (r) { return !inGroup[r.id]; }).map(function (r) { return r.id; }));
        await select(ctx, slide, ids);
        notify("Grouped into " + plural(groups.length, word) + ".", "ok");
      });
    };
  }

  // ---- Tools ------------------------------------------------------------------------------------

  // Text mode (a text selection inside one box) vs shape mode (whole boxes).
  async function textTargets(ctx) {
    var sel = await readSelection(ctx);
    var tr = sel.items.length > 1 ? null : await selectedText(ctx);
    if (tr && tr.length > 0) return { range: tr, items: sel.items };
    return { range: null, items: sel.items };
  }

  async function convertToDots() {
    return PowerPoint.run(async function (ctx) {
      var t = await textTargets(ctx);
      if (t.range) {
        t.range.text = Geo.toDots(t.range.text);
        await ctx.sync();
        return notify("Selected text replaced with dots.", "ok");
      }
      if (!t.items.length) return warn("Select text boxes (or some text) first.");
      var pairs = await textFrames(ctx, t.items, "hasText");
      var ranges = pairs.map(function (p) { var r = p.frame.textRange; r.load("text"); return r; });
      await ctx.sync();
      var n = 0;
      ranges.forEach(function (r) { if (r.text.trim()) { r.text = Geo.toDots(r.text); n++; } });
      await ctx.sync();
      notify(n ? "Replaced the text of " + plural(n, "shape") + " with dots." : "None of the selected shapes has text.", n ? "ok" : "warn");
    });
  }

  async function togglePlaceholders() {
    if (!supports("1.10")) return warn("Toggling placeholders needs a newer PowerPoint (API 1.10).");
    return PowerPoint.run(async function (ctx) {
      var slides = await allSlides(ctx, "items/id,items/type,items/visible");
      var phs = [];
      slides.forEach(function (s) { s.shapes.forEach(function (sh) { if (sh.type === "Placeholder") phs.push(sh); }); });
      var frames = phs.map(function (sh) { var f = sh.getTextFrameOrNullObject(); f.load("hasText"); return f; });
      var tags = phs.map(function (sh) { var t = sh.tags.getItemOrNullObject(TAG.hidden); t.load("value"); return t; });
      await ctx.sync();
      var empty = phs.filter(function (sh, i) { return !frames[i].isNullObject && !frames[i].hasText; });
      var toHide = empty.filter(function (sh) { return sh.visible; });
      if (toHide.length) {
        toHide.forEach(function (sh) { sh.visible = false; sh.tags.add(TAG.hidden, "1"); });
        await ctx.sync();
        return notify("Hid " + plural(toHide.length, "empty placeholder") + ". Press again to show them.", "ok");
      }
      var hidden = phs.filter(function (sh, i) { return !tags[i].isNullObject; });
      hidden.forEach(function (sh) { sh.visible = true; sh.tags.delete(TAG.hidden); });
      await ctx.sync();
      notify(hidden.length ? "Showed " + plural(hidden.length, "placeholder") + " again." : "No empty placeholders to hide.", "ok");
    });
  }

  async function deleteObjects() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      var targets = sel.rects.filter(function (r) { return r.type !== "Placeholder"; });
      if (!targets.length) return warn(sel.rects.length ? "Placeholders are left alone; select a normal object." : "Select the object to delete from all slides.");
      var selFrames = await textFrames(ctx, sel.items.filter(function (s) { return s.type !== "Placeholder"; }), "hasText");
      var selRanges = selFrames.map(function (p) { var r = p.frame.textRange; r.load("text"); return { id: p.shape.id, r: r }; });
      await ctx.sync();
      var textOf = {};
      selRanges.forEach(function (x) { textOf[x.id] = x.r.text.trim(); });

      function same(a, b) {
        return a.type === b.type && ["left", "top", "width", "height"].every(function (k) { return Math.abs(a[k] - b[k]) <= 0.5; });
      }
      var slides = await allSlides(ctx);
      var candidates = [];
      slides.forEach(function (s) {
        s.shapes.forEach(function (sh) {
          var t = targets.find(function (r) { return same(r, sh); });
          if (t) candidates.push({ shape: sh, target: t });
        });
      });
      var needText = candidates.filter(function (c) { return textOf[c.target.id] !== undefined; });
      var pairs = await textFrames(ctx, needText.map(function (c) { return c.shape; }), "hasText");
      var ranges = {};
      pairs.forEach(function (p) { var r = p.frame.textRange; r.load("text"); ranges[p.shape.id] = r; });
      await ctx.sync();
      var n = 0, slidesHit = {};
      slides.forEach(function (s, si) {
        s.shapes.forEach(function (sh) {
          var c = candidates.find(function (x) { return x.shape === sh; });
          if (!c) return;
          var want = textOf[c.target.id];
          if (want !== undefined && (!ranges[sh.id] || ranges[sh.id].text.trim() !== want)) return;
          sh.delete(); n++; slidesHit[si] = 1;
        });
      });
      await ctx.sync();
      notify("Deleted " + plural(n, "object") + " on " + plural(Object.keys(slidesHit).length, "slide") + ". Undo with ⌘Z / Ctrl+Z.", "ok");
    });
  }

  // ---- Text ------------------------------------------------------------------------------------

  function margins(delta) {
    return async function () {
      return PowerPoint.run(async function (ctx) {
        var sel = await readSelection(ctx);
        if (!sel.items.length) return warn("Select one or more text boxes first.");
        var pairs = await textFrames(ctx, sel.items, MARGIN_KEYS.join(","));
        if (!pairs.length) return warn("None of the selected shapes holds text.");
        pairs.forEach(function (p) {
          MARGIN_KEYS.forEach(function (k) { p.frame[k] = Math.max(0, Math.round((p.frame[k] + delta) * 100) / 100); });
        });
        await ctx.sync();
        notify((delta > 0 ? "Increased" : "Decreased") + " text margins by 0.1 cm on " + plural(pairs.length, "shape") + ".", "ok");
      });
    };
  }

  async function splitTextbox() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      var boxes = sel.items.filter(function (s) { return s.type === "TextBox" || s.type === "GeometricShape"; });
      if (!boxes.length) return warn("Select a text box with several paragraphs.");
      var slide = currentSlide(ctx);
      var info = boxes.map(function (s) {
        var tf = s.textFrame;
        tf.load(MARGIN_KEYS.concat(["wordWrap", "autoSizeSetting", "verticalAlignment"]).join(","));
        var tr = tf.textRange;
        tr.load("text");
        tr.font.load("name,size,color,bold,italic");
        tr.paragraphFormat.load("horizontalAlignment");
        return { s: s, tf: tf, tr: tr };
      });
      await ctx.sync();
      var created = [], split = 0;
      info.forEach(function (x) {
        var lines = Geo.paragraphs(x.tr.text).filter(function (l) { return l.trim(); });
        if (lines.length < 2) return;
        split++;
        var h = x.s.height / lines.length;
        lines.forEach(function (line, i) {
          var nb = slide.shapes.addTextBox(line, { left: x.s.left, top: x.s.top + i * h, width: x.s.width, height: h });
          nb.name = (x.s.name || "Text") + " " + (i + 1);
          var tf = nb.textFrame;
          MARGIN_KEYS.forEach(function (k) { tf[k] = x.tf[k]; });
          tf.wordWrap = x.tf.wordWrap;
          if (x.tf.autoSizeSetting && x.tf.autoSizeSetting !== "AutoSizeMixed") tf.autoSizeSetting = x.tf.autoSizeSetting;
          if (x.tf.verticalAlignment) tf.verticalAlignment = x.tf.verticalAlignment;
          var f = x.tr.font, nf = tf.textRange.font;
          if (f.name) nf.name = f.name;
          if (f.size) nf.size = f.size;
          if (f.color) nf.color = f.color;
          if (f.bold !== null && f.bold !== undefined) nf.bold = f.bold;
          if (f.italic !== null && f.italic !== undefined) nf.italic = f.italic;
          if (x.tr.paragraphFormat.horizontalAlignment) tf.textRange.paragraphFormat.horizontalAlignment = x.tr.paragraphFormat.horizontalAlignment;
          nb.load("id");
          created.push(nb);
        });
        x.s.delete();
      });
      if (!split) return warn("The selected text box has only one paragraph.");
      await ctx.sync();
      await select(ctx, slide, created.map(function (c) { return c.id; }));
      notify("Split into " + plural(created.length, "text box") + ".", "ok");
    });
  }

  async function swapContrast() {
    return PowerPoint.run(async function (ctx) {
      var t = await textTargets(ctx);
      if (t.range) {
        t.range.font.load("color");
        await ctx.sync();
        t.range.font.color = Geo.contrastColor(t.range.font.color);
        await ctx.sync();
        return notify("Swapped the contrast of the selected text.", "ok");
      }
      if (!t.items.length) return warn("Select text boxes (or some text) first.");
      var pairs = await textFrames(ctx, t.items, "hasText");
      var fonts = pairs.map(function (p) { var f = p.frame.textRange.font; f.load("color"); return f; });
      await ctx.sync();
      fonts.forEach(function (f) { f.color = Geo.contrastColor(f.color); });
      await ctx.sync();
      notify("Swapped text contrast on " + plural(fonts.length, "shape") + ".", "ok");
    });
  }

  function textFrameSetting(label, apply) {
    return async function () {
      return PowerPoint.run(async function (ctx) {
        var sel = await readSelection(ctx);
        if (!sel.items.length) return warn("Select one or more text boxes first.");
        var pairs = await textFrames(ctx, sel.items, "wordWrap");
        if (!pairs.length) return warn("None of the selected shapes holds text.");
        pairs.forEach(function (p) { apply(p.frame); });
        await ctx.sync();
        notify(label + " on " + plural(pairs.length, "shape") + ".", "ok");
      });
    };
  }

  // ---- Other ---------------------------------------------------------------------------------

  async function shapeAction() {
    return PowerPoint.run(async function (ctx) {
      var sel = await readSelection(ctx);
      var lines = sel.rects.filter(function (r) { return r.type === "Line"; });
      if (!lines.length) return warn("Shape action straightens lines: select one or more lines.");
      var updates = lines.map(Geo.straighten).filter(Boolean);
      if (updates.length) await applyUpdates(ctx, sel.items, updates);
      notify("Straightened " + plural(updates.length, "line") + ".", "ok");
    });
  }

  function showPanel() { return Office.addin.showAsTaskpane(); }

  // ---- command table -------------------------------------------------------------------------

  var HANDLERS = {
    AlignLeft:     layout("Align left",    function (r, o) { return Geo.align(r, "left", o); }),
    AlignRight:    layout("Align right",   function (r, o) { return Geo.align(r, "right", o); }),
    AlignCenter:   layout("Align center",  function (r, o) { return Geo.align(r, "center", o); }),
    AlignTop:      layout("Align top",     function (r, o) { return Geo.align(r, "top", o); }),
    AlignBottom:   layout("Align bottom",  function (r, o) { return Geo.align(r, "bottom", o); }),
    AlignMiddle:   layout("Align middle",  function (r, o) { return Geo.align(r, "middle", o); }),
    DistributeH:   layout("Distribute horizontally", function (r, o) { return Geo.distribute(r, "horizontal", o); }),
    DistributeV:   layout("Distribute vertically",   function (r, o) { return Geo.distribute(r, "vertical", o); }),
    SameSize:      layout("Same size",   function (r) { return Geo.matchSize(r, "both"); }),
    SameWidth:     layout("Same width",  function (r) { return Geo.matchSize(r, "width"); }),
    SameHeight:    layout("Same height", function (r) { return Geo.matchSize(r, "height"); }),
    InsertTextbox: insertTextbox,
    InsertLegend: insertLegend,
    InsertFootnote: insertFootnote,
    InsertSticker: insertSticker,
    InsertSource: insertSource,
    StickyNote: stickyNote,
    DeleteStickies: deleteStickies,
    SelectSimilar: selectSimilar,
    CopyPosition: copyPosition,
    PastePosition: pastePosition,
    SwapPositions: layout("Swap", function (r) { return Geo.swap(r); }),
    GroupRows: groupBy("rows"),
    GroupColumns: groupBy("columns"),
    ConvertToDots: convertToDots,
    TogglePlaceholders: togglePlaceholders,
    DeleteObjects: deleteObjects,
    IncreaseMargin: margins(MARGIN_STEP),
    DecreaseMargin: margins(-MARGIN_STEP),
    SplitTextbox: splitTextbox,
    SwapContrast: swapContrast,
    AutofitOn:  textFrameSetting("Resize shape to fit text turned on",  function (f) { f.autoSizeSetting = "AutoSizeShapeToFitText"; }),
    AutofitOff: textFrameSetting("Resize shape to fit text turned off", function (f) { f.autoSizeSetting = "AutoSizeNone"; }),
    WrapOn:     textFrameSetting("Word wrap turned on",  function (f) { f.wordWrap = true; }),
    WrapOff:    textFrameSetting("Word wrap turned off", function (f) { f.wordWrap = false; }),
    ShapeAction: shapeAction,
    ShowPanel: showPanel,
    StretchLeft:   layout("Stretch left",   function (r, o) { return Geo.stretch(r, "left", o); }),
    StretchRight:  layout("Stretch right",  function (r, o) { return Geo.stretch(r, "right", o); }),
    StretchTop:    layout("Stretch top",    function (r, o) { return Geo.stretch(r, "top", o); }),
    StretchBottom: layout("Stretch bottom", function (r, o) { return Geo.stretch(r, "bottom", o); })
  };

  // Runs one action; "event" is set when it came from a ribbon button.
  function run(id, event) {
    var handler = HANDLERS[id];
    var p = handler
      ? enqueue(handler).catch(function (err) { notify(describeError(err), "error"); })
      : Promise.resolve(notify("Unknown action " + id, "error"));
    return p.then(function () {
      if (event && typeof event.completed === "function") event.completed();
    });
  }

  function setMode(mode) {
    state.mode = mode === "edge" ? "edge" : "first";
    save("mode", state.mode);
  }

  if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
    Defs.ACTIONS.forEach(function (a) {
      Office.actions.associate(a.id, function (event) { return run(a.id, event); });
    });
  }

  root.DeckCore = {
    state: state,
    run: run,
    setMode: setMode,
    supports: supports,
    onMessage: function (fn) { listeners.push(fn); },
    HANDLERS: HANDLERS,
    load: load,
    save: save
  };
})(typeof self !== "undefined" ? self : this);
