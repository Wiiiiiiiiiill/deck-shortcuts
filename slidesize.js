/*
 * Deck Shortcuts - read the slide size.
 *
 * The released PowerPoint JavaScript API has no "slide width/height" property,
 * so the size is read once from the slide's own file: Slide.exportAsBase64()
 * (PowerPointApi 1.8) returns a one-slide .pptx, and its ppt/presentation.xml
 * holds <p:sldSz cx=".." cy=".."/> in EMU (12700 EMU = 1 pt).
 * The result is cached per document. Falls back to 16:9 (960 x 540 pt).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.DeckSlideSize = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var DEFAULT = { width: 960, height: 540, source: "default (16:9)" };
  var EMU_PER_PT = 12700;

  function base64ToBytes(b64) {
    var bin = (typeof atob === "function") ? atob(b64) : Buffer.from(b64, "base64").toString("binary");
    var out = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  function inflateRaw(data) {
    if (typeof DecompressionStream === "undefined") {
      return Promise.reject(new Error("DecompressionStream not available"));
    }
    var stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Response(stream).arrayBuffer().then(function (buf) {
      return new TextDecoder().decode(buf);
    });
  }

  // Minimal ZIP reader: finds one entry by name through the central directory.
  function readZipEntry(bytes, name) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var eocd = -1;
    var stop = Math.max(0, bytes.length - 22 - 65535);
    for (var i = bytes.length - 22; i >= stop; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) return Promise.reject(new Error("Not a zip file"));
    var count = dv.getUint16(eocd + 10, true);
    var p = dv.getUint32(eocd + 16, true);
    var dec = new TextDecoder();
    for (var n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) return Promise.reject(new Error("Bad central directory"));
      var method = dv.getUint16(p + 10, true);
      var csize = dv.getUint32(p + 20, true);
      var nlen = dv.getUint16(p + 28, true);
      var xlen = dv.getUint16(p + 30, true);
      var clen = dv.getUint16(p + 32, true);
      var lho = dv.getUint32(p + 42, true);
      var fname = dec.decode(bytes.subarray(p + 46, p + 46 + nlen));
      if (fname === name) {
        var lnlen = dv.getUint16(lho + 26, true);
        var lxlen = dv.getUint16(lho + 28, true);
        var start = lho + 30 + lnlen + lxlen;
        var data = bytes.subarray(start, start + csize);
        if (method === 0) return Promise.resolve(dec.decode(data));
        if (method === 8) return inflateRaw(data);
        return Promise.reject(new Error("Unsupported zip method " + method));
      }
      p += 46 + nlen + xlen + clen;
    }
    return Promise.reject(new Error(name + " not found"));
  }

  function parseSlideSize(presentationXml) {
    var tag = /<p:sldSz\b[^>]*>/.exec(presentationXml);
    if (!tag) return null;
    var cx = /\bcx="(\d+)"/.exec(tag[0]);
    var cy = /\bcy="(\d+)"/.exec(tag[0]);
    if (!cx || !cy) return null;
    return { width: Number(cx[1]) / EMU_PER_PT, height: Number(cy[1]) / EMU_PER_PT };
  }

  function sizeFromPptxBase64(b64) {
    return readZipEntry(base64ToBytes(b64), "ppt/presentation.xml").then(parseSlideSize);
  }

  var cache = {};

  function docKey() {
    try { return (Office.context.document && Office.context.document.url) || "current"; }
    catch (e) { return "current"; }
  }

  // Use inside PowerPoint.run. Resolves to { width, height, source }.
  function get(context) {
    var key = docKey();
    if (cache[key]) return Promise.resolve(cache[key]);
    var canExport = false;
    try { canExport = Office.context.requirements.isSetSupported("PowerPointApi", "1.8"); } catch (e) {}
    if (!canExport) return Promise.resolve(DEFAULT);
    var slide = context.presentation.getSelectedSlides().getItemAt(0);
    var result = slide.exportAsBase64();
    return context.sync()
      .then(function () { return sizeFromPptxBase64(result.value); })
      .then(function (size) {
        if (!size) return DEFAULT;
        size.source = "read from presentation";
        cache[key] = size;
        return size;
      })
      .catch(function () { return DEFAULT; });
  }

  function reset() { cache = {}; }

  return { get: get, reset: reset, DEFAULT: DEFAULT, sizeFromPptxBase64: sizeFromPptxBase64, parseSlideSize: parseSlideSize };
});
