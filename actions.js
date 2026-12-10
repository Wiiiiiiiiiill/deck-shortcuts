/*
 * Deck Shortcuts - the single list of actions and their keys.
 *
 * Keys follow Formato's published list (getformato.com/pptshortcuts-shortcuts)
 * for both Windows and Mac. Used by the task pane (cheat sheet) and by
 * scripts/build.js, which writes shortcuts.json and the ribbon from this list.
 *
 * Key strings use Office's add-in shortcut syntax: modifiers joined with "+",
 * then exactly one key. On a Mac, "Ctrl" is Control (⌃), "Alt" is Option (⌥)
 * and "Command" is ⌘. A key of null means "no shortcut, ribbon and panel only".
 *
 * Flags:
 *   winExtra: the Windows key is ours, because Formato has that action on its
 *             toolbar only (an Office shortcut needs a Windows key as well).
 *   extra:    not in Formato's list at all.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.DeckActions = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  function a(id, group, label, win, mac, desc, flags) {
    var o = { id: id, group: group, label: label, win: win, mac: mac, desc: desc };
    for (var k in (flags || {})) o[k] = flags[k];
    return o;
  }

  var G_ALIGN = "Align & distribute", G_RESIZE = "Resize", G_INSERT = "Insert", G_ARRANGE = "Arrange",
      G_TOOLS = "Tools", G_TEXT = "Text", G_OTHER = "Other", G_EXTRA = "Extras";

  var ACTIONS = [
    a("AlignLeft",   G_ALIGN, "Align left",    "Ctrl+Alt+Left",  "Ctrl+Command+Left",  "Line up left edges to the first-selected shape. One shape: align to the slide."),
    a("AlignRight",  G_ALIGN, "Align right",   "Ctrl+Alt+Right", "Ctrl+Command+Right", "Line up right edges to the first-selected shape. One shape: align to the slide."),
    a("AlignCenter", G_ALIGN, "Align center",  "Ctrl+Alt+C",     "Ctrl+Command+C",     "Line up horizontal centres to the first-selected shape. One shape: align to the slide."),
    a("AlignTop",    G_ALIGN, "Align top",     "Ctrl+Alt+Up",    "Ctrl+Command+Up",    "Line up top edges to the first-selected shape. One shape: align to the slide."),
    a("AlignBottom", G_ALIGN, "Align bottom",  "Ctrl+Alt+Down",  "Ctrl+Command+Down",  "Line up bottom edges to the first-selected shape. One shape: align to the slide."),
    a("AlignMiddle", G_ALIGN, "Align middle",  "Ctrl+Alt+M",     "Ctrl+Command+M",     "Line up vertical middles to the first-selected shape. One shape: align to the slide."),
    a("DistributeH", G_ALIGN, "Distribute horizontally", "Alt+Shift+H", "Ctrl+Command+H", "Equal horizontal gaps between 3 or more shapes. One shape: centre it on the slide."),
    a("DistributeV", G_ALIGN, "Distribute vertically",   "Alt+Shift+V", "Ctrl+Command+V", "Equal vertical gaps between 3 or more shapes. One shape: centre it on the slide."),

    a("SameSize",   G_RESIZE, "Same size",   "Alt+Z",        "Ctrl+Z",             "Give the other shapes the first-selected shape's width and height."),
    a("SameWidth",  G_RESIZE, "Same width",  "Ctrl+Alt+E",   "Ctrl+Command+E",     "Give the other shapes the first-selected shape's width."),
    a("SameHeight", G_RESIZE, "Same height", "Ctrl+Shift+E", "Command+Shift+E",    "Give the other shapes the first-selected shape's height."),

    a("InsertTextbox",  G_INSERT, "Text box",   "Alt+Q",       "Ctrl+Q",           "Insert a standard text box: no margins, wraps text, grows to fit."),
    a("InsertLegend",   G_INSERT, "Legend",     "Ctrl+Alt+L",  "Ctrl+Command+L",   "Insert a legend entry (colour square + label). Uses the selected shape's fill colour; stacks under earlier entries."),
    a("InsertFootnote", G_INSERT, "Footnote",   "Ctrl+Alt+F",  "Ctrl+Shift+F",     "Put the next footnote number after the word at the cursor and add the footnote line at the bottom of the slide."),
    a("InsertSticker",  G_INSERT, "Sticker",    "Ctrl+Alt+K",  "Ctrl+Command+K",   "Add a 'PRELIMINARY' sticker top right. With a sticker selected: cycle Draft, Confidential, For discussion, Illustrative, Backup."),
    a("InsertSource",   G_INSERT, "Source",     "Ctrl+Alt+S",  "Ctrl+Command+S",   "Add a 'Source:' line at the bottom left, or select the one already there."),
    a("StickyNote",     G_INSERT, "Sticky note", "Ctrl+0",     "Command+0",        "Add a yellow sticky note for ideas and comments."),
    a("DeleteStickies", G_INSERT, "Delete all stickies", "Ctrl+Alt+Shift+0", "Ctrl+Shift+0", "Delete every sticky note this add-in created, on all slides.", { winExtra: true }),

    a("SelectSimilar", G_ARRANGE, "Select similar",  "Ctrl+Alt+Shift+S", "Ctrl+S", "Select all shapes on the slide of the same type and fill as the selection.", { winExtra: true }),
    a("CopyPosition",  G_ARRANGE, "Copy position",   "Ctrl+1",      "Ctrl+1",      "Remember the position of the selected shape(s)."),
    a("PastePosition", G_ARRANGE, "Paste position",  "Ctrl+2",      "Ctrl+2",      "Move the selected shape(s) to the copied position. Same count: one-to-one in selection order."),
    a("SwapPositions", G_ARRANGE, "Swap objects",    "Alt+Shift+S", "Ctrl+3",      "Swap the positions of two selected shapes."),
    a("GroupRows",     G_ARRANGE, "Group as rows",    null, null, "Group the selection into rows: shapes whose tops, middles or bottoms line up."),
    a("GroupColumns",  G_ARRANGE, "Group as columns", null, null, "Group the selection into columns: shapes whose lefts, centres or rights line up."),

    a("ConvertToDots",      G_TOOLS, "Convert to dots",     null, null, "Replace the text of the selected text boxes (or the selected text) with '...'."),
    a("TogglePlaceholders", G_TOOLS, "Toggle placeholders", "Ctrl+Alt+Shift+P", "Ctrl+Command+P", "Hide empty placeholders (title, subtitle...) on all slides; press again to show them.", { winExtra: true }),
    a("DeleteObjects",      G_TOOLS, "Delete objects",      "Ctrl+Alt+Shift+O", "Ctrl+Command+O", "Delete the selected object and every identical copy (same type, position, size and text) on other slides.", { winExtra: true }),

    a("IncreaseMargin", G_TEXT, "Increase margin",    "Alt+Shift++", "Ctrl+Command+0", "Add 0.1 cm to all four text margins of the selected text boxes."),
    a("DecreaseMargin", G_TEXT, "Decrease margin",    "Alt+Shift+-", "Ctrl+Command+9", "Take 0.1 cm off all four text margins (down to zero)."),
    a("SplitTextbox",   G_TEXT, "Split text box",     "Ctrl+Alt+J",  "Ctrl+Command+J", "Split the selected text box into one text box per paragraph."),
    a("SwapContrast",   G_TEXT, "Swap contrast",      "Alt+Shift+O", "Command+Shift+O", "Switch dark text to white and light text to black."),
    a("AutofitOn",      G_TEXT, "Autoformat",         "Ctrl+8",       "Command+8",       "Resize shape to fit text."),
    a("AutofitOff",     G_TEXT, "Disable autoformat", "Ctrl+Shift+8", "Command+Shift+8", "Stop resizing shape to fit text."),
    a("WrapOn",         G_TEXT, "Word wrap",          "Ctrl+7",       "Command+7",       "Wrap text in shape."),
    a("WrapOff",        G_TEXT, "Disable word wrap",  "Ctrl+Shift+7", "Command+Shift+7", "Don't wrap text in shape."),

    a("ShapeAction", G_OTHER, "Shape action",   "Ctrl+T",     "Ctrl+T",         "Straighten the selected lines (snap to horizontal or vertical)."),
    a("ShowPanel",   G_OTHER, "Shortcut list",  "Ctrl+Alt+Q", "Ctrl+Command+I", "Open the panel with every shortcut and the settings."),

    a("StretchLeft",   G_EXTRA, "Stretch left edge",   "Ctrl+Alt+Shift+Left",  "Ctrl+Command+Shift+Left",  "Move each shape's left edge to the first-selected shape's left edge.", { extra: true }),
    a("StretchRight",  G_EXTRA, "Stretch right edge",  "Ctrl+Alt+Shift+Right", "Ctrl+Command+Shift+Right", "Move each shape's right edge to the first-selected shape's right edge.", { extra: true }),
    a("StretchTop",    G_EXTRA, "Stretch top edge",    "Ctrl+Alt+Shift+Up",    "Ctrl+Command+Shift+Up",    "Move each shape's top edge to the first-selected shape's top edge.", { extra: true }),
    a("StretchBottom", G_EXTRA, "Stretch bottom edge", "Ctrl+Alt+Shift+Down",  "Ctrl+Command+Shift+Down",  "Move each shape's bottom edge to the first-selected shape's bottom edge.", { extra: true })
  ];

  var GROUPS = [G_ALIGN, G_RESIZE, G_INSERT, G_ARRANGE, G_TOOLS, G_TEXT, G_OTHER, G_EXTRA];

  // Formato entries that PowerPoint for Mac already has with the same keys.
  var MAC_BUILT_IN = [
    { label: "Bring forward", mac: "Alt+Shift+Command+F" },
    { label: "Bring to front", mac: "Shift+Command+F" },
    { label: "Send backward", mac: "Alt+Shift+Command+B" },
    { label: "Send to back", mac: "Shift+Command+B" }
  ];

  // Splits a key string into modifiers and key; handles "Alt+Shift++".
  function parseKey(key) {
    if (/\+\+$/.test(key)) return { mods: key.slice(0, -2).split("+"), key: "+" };
    var parts = key.split("+");
    return { mods: parts.slice(0, -1), key: parts[parts.length - 1] };
  }

  var ARROWS = { Left: "←", Right: "→", Up: "↑", Down: "↓" };
  var MAC_SYMBOL = { Ctrl: "⌃", Control: "⌃", Alt: "⌥", Option: "⌥", Shift: "⇧", Command: "⌘", Cmd: "⌘" };
  var MAC_ORDER = ["⌃", "⌥", "⇧", "⌘"];

  // Key string -> list of chips for one platform ("mac" or "win").
  function chips(key, platform) {
    if (!key) return [];
    var p = parseKey(key);
    var k = ARROWS[p.key] || p.key.toUpperCase();
    if (platform === "mac") {
      var mods = p.mods.map(function (m) { return MAC_SYMBOL[m] || m; });
      mods.sort(function (x, y) { return MAC_ORDER.indexOf(x) - MAC_ORDER.indexOf(y); });
      return mods.concat([k]);
    }
    return p.mods.map(function (m) { return m === "Command" || m === "Cmd" ? "Ctrl" : m; }).concat([k]);
  }

  function display(key, platform) {
    if (!key) return "";
    var c = chips(key, platform);
    return platform === "mac" ? c.join("") : c.join("+");
  }

  // The shortcuts.json document (add-in only manifest format). Actions with
  // no key at all are left out: they run from the ribbon and the panel.
  function shortcutsJson() {
    var keyed = ACTIONS.filter(function (x) { return x.win || x.mac; });
    return {
      actions: keyed.map(function (x) { return { id: x.id, type: "ExecuteFunction", name: x.label }; }),
      shortcuts: keyed.map(function (x) {
        return { action: x.id, key: { default: x.win, windows: x.win, mac: x.mac } };
      })
    };
  }

  return {
    ACTIONS: ACTIONS, GROUPS: GROUPS, MAC_BUILT_IN: MAC_BUILT_IN,
    parseKey: parseKey, chips: chips, display: display, shortcutsJson: shortcutsJson
  };
});
