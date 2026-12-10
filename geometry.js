/*
 * Deck Shortcuts - layout maths.
 *
 * Pure functions: they take plain rectangles ({ id, left, top, width, height },
 * in points, in selection order) and return the changes to make. Nothing here
 * talks to PowerPoint, so it can be unit tested in Node.
 *
 * Reference rules (same as the consulting toolbars):
 *   - One shape selected     -> it is aligned / stretched to the slide.
 *   - Several shapes, mode "first" (default) -> the FIRST shape you selected is
 *     the anchor and does not move; the others line up to it.
 *   - Several shapes, mode "edge" -> PowerPoint's own behaviour: align to the
 *     outermost edge of the selection (leftmost left, topmost top, ...).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.DeckGeometry = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var EPS = 0.01; // points; smaller differences are not worth writing back
  var MIN_SIZE = 1; // never shrink a shape below 1pt

  function rect(s) {
    return {
      id: s.id, left: s.left, top: s.top, width: s.width, height: s.height,
      right: s.left + s.width, bottom: s.top + s.height,
      cx: s.left + s.width / 2, cy: s.top + s.height / 2
    };
  }

  function bounds(shapes) {
    var b = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
    shapes.forEach(function (s) {
      var r = rect(s);
      b.left = Math.min(b.left, r.left); b.top = Math.min(b.top, r.top);
      b.right = Math.max(b.right, r.right); b.bottom = Math.max(b.bottom, r.bottom);
    });
    b.width = b.right - b.left; b.height = b.bottom - b.top;
    b.cx = b.left + b.width / 2; b.cy = b.top + b.height / 2;
    return b;
  }

  function slideRect(slide) {
    return rect({ id: "slide", left: 0, top: 0, width: slide.width, height: slide.height });
  }

  // Which rectangle to line up to, and which shapes move.
  // Returns { ref, movers, kind } where kind is "slide" | "first" | "edge".
  function reference(shapes, slide, mode) {
    if (shapes.length === 1) {
      return { ref: slideRect(slide), movers: shapes, kind: "slide" };
    }
    if (mode === "edge") {
      return { ref: bounds(shapes), movers: shapes, kind: "edge" };
    }
    return { ref: rect(shapes[0]), movers: shapes.slice(1), kind: "first" };
  }

  // Keep only the properties that actually change.
  function change(shape, props) {
    var out = { id: shape.id };
    var any = false;
    Object.keys(props).forEach(function (k) {
      if (Math.abs(props[k] - shape[k]) > EPS) { out[k] = props[k]; any = true; }
    });
    return any ? out : null;
  }

  function compact(list) { return list.filter(Boolean); }

  function needSlide(shapes, slide) {
    return shapes.length === 1 && !(slide && slide.width > 0 && slide.height > 0);
  }

  // ---- Align -------------------------------------------------------------

  function align(shapes, side, opts) {
    opts = opts || {};
    if (!shapes.length) return { updates: [], message: "Select one or more shapes first." };
    if (needSlide(shapes, opts.slide)) return { updates: [], message: "Couldn't read the slide size." };
    var r = reference(shapes, opts.slide, opts.mode);
    var ref = r.ref;
    var updates = r.movers.map(function (s) {
      switch (side) {
        case "left":   return change(s, { left: ref.left });
        case "right":  return change(s, { left: ref.right - s.width });
        case "top":    return change(s, { top: ref.top });
        case "bottom": return change(s, { top: ref.bottom - s.height });
        case "center": return change(s, { left: ref.cx - s.width / 2 });
        case "middle": return change(s, { top: ref.cy - s.height / 2 });
        default: throw new Error("Unknown side: " + side);
      }
    });
    return { updates: compact(updates), kind: r.kind };
  }

  // ---- Stretch -----------------------------------------------------------
  // Moves one edge of each shape to the reference edge; the opposite edge
  // stays where it is. Shapes that would end up with no size are skipped.

  function stretch(shapes, side, opts) {
    opts = opts || {};
    if (!shapes.length) return { updates: [], message: "Select one or more shapes first." };
    if (needSlide(shapes, opts.slide)) return { updates: [], message: "Couldn't read the slide size." };
    var r = reference(shapes, opts.slide, opts.mode);
    var ref = r.ref;
    var skipped = 0;
    var updates = r.movers.map(function (s) {
      var q = rect(s), w, h;
      switch (side) {
        case "left":
          w = q.right - ref.left;
          if (w < MIN_SIZE) { skipped++; return null; }
          return change(s, { left: ref.left, width: w });
        case "right":
          w = ref.right - q.left;
          if (w < MIN_SIZE) { skipped++; return null; }
          return change(s, { width: w });
        case "top":
          h = q.bottom - ref.top;
          if (h < MIN_SIZE) { skipped++; return null; }
          return change(s, { top: ref.top, height: h });
        case "bottom":
          h = ref.bottom - q.top;
          if (h < MIN_SIZE) { skipped++; return null; }
          return change(s, { height: h });
        default: throw new Error("Unknown side: " + side);
      }
    });
    var res = { updates: compact(updates), kind: r.kind };
    if (skipped) res.message = skipped + " shape(s) skipped: the edge would cross the opposite edge.";
    return res;
  }

  // ---- Distribute --------------------------------------------------------
  // 3+ shapes: equal gaps between the outermost two, which stay put.
  // 1 shape: centre it on the slide along that axis.

  function distribute(shapes, axis, opts) {
    opts = opts || {};
    var horiz = axis === "horizontal";
    if (shapes.length === 1) {
      return align(shapes, horiz ? "center" : "middle", opts);
    }
    if (shapes.length < 3) {
      return { updates: [], message: "Select at least 3 shapes to distribute (or 1 to centre it on the slide)." };
    }
    var pos = horiz ? "left" : "top";
    var size = horiz ? "width" : "height";
    var sorted = shapes.slice().sort(function (a, b) {
      return (a[pos] - b[pos]) || ((a[pos] + a[size] / 2) - (b[pos] + b[size] / 2));
    });
    var first = sorted[0];
    var last = sorted[sorted.length - 1];
    var span = (last[pos] + last[size]) - first[pos];
    var total = sorted.reduce(function (acc, s) { return acc + s[size]; }, 0);
    var gap = (span - total) / (sorted.length - 1);
    var cursor = first[pos] + first[size] + gap;
    var updates = [];
    for (var i = 1; i < sorted.length - 1; i++) {
      var s = sorted[i];
      var p = {}; p[pos] = cursor;
      updates.push(change(s, p));
      cursor += s[size] + gap;
    }
    var res = { updates: compact(updates), gap: gap };
    if (gap < 0) res.message = "Shapes overlap: the span is narrower than the shapes, so gaps are negative.";
    return res;
  }

  // ---- Size --------------------------------------------------------------
  // Everyone takes the first-selected shape's width and/or height.
  // The top-left corner stays put, as with PowerPoint's own size boxes.

  function matchSize(shapes, dim) {
    if (shapes.length < 2) return { updates: [], message: "Select 2 or more shapes; the first one you select sets the size." };
    var a = shapes[0];
    var updates = shapes.slice(1).map(function (s) {
      var p = {};
      if (dim === "width" || dim === "both") p.width = a.width;
      if (dim === "height" || dim === "both") p.height = a.height;
      return change(s, p);
    });
    return { updates: compact(updates) };
  }

  // ---- Swap --------------------------------------------------------------
  // Exchanges the top-left corners of exactly two shapes.

  function swap(shapes) {
    if (shapes.length !== 2) return { updates: [], message: "Select exactly 2 shapes to swap." };
    var a = shapes[0], b = shapes[1];
    return { updates: compact([change(a, { left: b.left, top: b.top }), change(b, { left: a.left, top: a.top })]) };
  }

  // ---- Paste position -------------------------------------------------------
  // Same number of shapes copied and selected: one-to-one in selection order.
  // Otherwise every selected shape goes to the first copied position.

  function pastePositions(copied, shapes) {
    if (!copied || !copied.length) return { updates: [], message: "Copy a position first." };
    if (!shapes.length) return { updates: [], message: "Select the shape(s) to move." };
    var oneToOne = copied.length === shapes.length;
    var updates = shapes.map(function (s, i) {
      var p = oneToOne ? copied[i] : copied[0];
      return change(s, { left: p.left, top: p.top });
    });
    return { updates: compact(updates) };
  }

  // ---- Group as rows / columns ------------------------------------------------
  // Two shapes belong together when their tops, middles or bottoms (rows) or
  // lefts, centres or rights (columns) are within `tol` points. Linked shapes
  // form one cluster. Returns clusters of 2+ ids, in reading order.

  function clusters(shapes, axis, tol) {
    tol = tol === undefined ? 2 : tol;
    var rows = axis === "rows";
    var keys = shapes.map(function (s) {
      var r = rect(s);
      return rows ? [r.top, r.cy, r.bottom] : [r.left, r.cx, r.right];
    });
    var parent = shapes.map(function (_, i) { return i; });
    function find(i) { while (parent[i] !== i) { parent[i] = parent[parent[i]]; i = parent[i]; } return i; }
    for (var i = 0; i < shapes.length; i++) {
      for (var j = i + 1; j < shapes.length; j++) {
        for (var k = 0; k < 3; k++) {
          if (Math.abs(keys[i][k] - keys[j][k]) <= tol) { parent[find(i)] = find(j); break; }
        }
      }
    }
    var groups = {};
    shapes.forEach(function (s, idx) { var r = find(idx); (groups[r] = groups[r] || []).push(s); });
    var pos = rows ? "top" : "left";
    return Object.keys(groups).map(function (k) { return groups[k]; })
      .filter(function (g) { return g.length > 1; })
      .map(function (g) { return g.slice().sort(function (x, y) { return x[rows ? "left" : "top"] - y[rows ? "left" : "top"]; }); })
      .sort(function (x, y) { return Math.min.apply(null, x.map(function (s) { return s[pos]; })) - Math.min.apply(null, y.map(function (s) { return s[pos]; })); })
      .map(function (g) { return g.map(function (s) { return s.id; }); });
  }

  // ---- Shape action: straighten a line -------------------------------------------

  function straighten(line) {
    var q = rect(line);
    if (line.width >= line.height) return change(line, { top: q.cy, height: 0 });
    return change(line, { left: q.cx, width: 0 });
  }

  // ---- Text helpers --------------------------------------------------------------------

  var SUP = { "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹" };
  function superscript(n) { return String(n).split("").map(function (d) { return SUP[d]; }).join(""); }

  // End (exclusive) of the word at or just before `pos`. Superscript digits
  // count as part of the word, so a second footnote lands after the first.
  var WORD = /[0-9A-Za-zÀ-ɏͰ-ϿЀ-ӿ'’_\-⁰¹²³⁴⁵⁶⁷⁸⁹]/;
  function wordEnd(text, pos) {
    pos = Math.max(0, Math.min(pos, text.length));
    var i = pos;
    if ((i >= text.length || !WORD.test(text[i])) && i > 0 && WORD.test(text[i - 1])) return i; // cursor right after a word
    while (i < text.length && WORD.test(text[i])) i++;
    return i;
  }

  // Paragraph separator PowerPoint used in this text (\r, \n or both).
  function paragraphSep(text) { return /\r\n/.test(text) ? "\r\n" : /\r/.test(text) ? "\r" : "\n"; }
  function paragraphs(text) { return String(text || "").split(/\r\n|\r|\n|\u000b/); }

  // Highest footnote number at the start of a line, plus one.
  function nextFootnote(text) {
    var max = 0;
    paragraphs(text).forEach(function (line) {
      var m = /^\s*(\d+)/.exec(line);
      if (m) max = Math.max(max, Number(m[1]));
    });
    return max + 1;
  }

  // Dots for every non-empty paragraph, keeping the line structure.
  function toDots(text) {
    var sep = paragraphSep(text);
    return paragraphs(text).map(function (l) { return l.trim() ? "..." : ""; }).join(sep);
  }

  // Light text becomes black; dark, mixed (null) or unknown becomes white.
  function contrastColor(color) {
    var m = /^#?([0-9a-f]{6})$/i.exec(color || "");
    if (!m) return "#FFFFFF";
    var n = parseInt(m[1], 16);
    var r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
    var lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255;
    return lum > 0.5 ? "#000000" : "#FFFFFF";
  }

  // ---- Placement of inserted elements (points; slide = { width, height }) -------------

  function margin(slide) { return Math.round(Math.min(28, slide.width * 0.03)); }

  function textboxRect(slide) {
    var w = Math.round(Math.min(240, slide.width * 0.3));
    return { left: Math.round((slide.width - w) / 2), top: Math.round(slide.height / 2 - 12), width: w, height: 24 };
  }

  function stickerRect(slide, text) {
    var m = margin(slide);
    var w = Math.round(12 + text.length * 7);
    return { left: slide.width - m - w, top: Math.round(m * 0.6), width: w, height: 20 };
  }

  function stickyRect(slide) {
    var w = Math.round(Math.min(220, slide.width * 0.25));
    var h = Math.round(Math.min(80, slide.height * 0.15));
    var m = margin(slide);
    return { left: slide.width - w - m, top: Math.round(m * 0.6) + 28, width: w, height: h };
  }

  // Legend entry: square + label; `below` = bottom of the previous entry, if any.
  function legendRects(slide, below) {
    var m = margin(slide);
    var top = below !== undefined && below !== null ? below + 4 : Math.round(m * 0.6) + 28;
    var left = slide.width - m - 130;
    return {
      swatch: { left: left, top: top + 2, width: 10, height: 10 },
      label: { left: left + 16, top: top, width: 114, height: 14 }
    };
  }

  function sourceRect(slide) {
    var m = margin(slide);
    return { left: m, top: slide.height - Math.round(m * 0.6) - 14, width: Math.round(slide.width * 0.7), height: 14 };
  }

  // The footnote block sits just above the source line.
  function footnoteRect(slide, height) {
    var s = sourceRect(slide);
    height = height || 14;
    return { left: s.left, top: s.top - 2 - height, width: s.width, height: height };
  }

  return {
    align: align,
    stretch: stretch,
    distribute: distribute,
    matchSize: matchSize,
    swap: swap,
    pastePositions: pastePositions,
    clusters: clusters,
    straighten: straighten,
    superscript: superscript,
    wordEnd: wordEnd,
    paragraphSep: paragraphSep,
    paragraphs: paragraphs,
    nextFootnote: nextFootnote,
    toDots: toDots,
    contrastColor: contrastColor,
    textboxRect: textboxRect,
    stickerRect: stickerRect,
    stickyRect: stickyRect,
    legendRects: legendRects,
    sourceRect: sourceRect,
    footnoteRect: footnoteRect,
    bounds: bounds,
    EPS: EPS
  };
});
