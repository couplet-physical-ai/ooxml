import { BOOKMARK_ANCHORS } from './chunk-FYS4BTHB.js';
import { styleModelOf, runOf, tableStyleAt, themeFontOf } from './chunk-JNQGRNCT.js';
import { setComboValue } from './chunk-LACM3QU7.js';
import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import { schema } from './chunk-QGWYIPRI.js';
import { findLocalizedControl } from './chunk-Z7YCQDRB.js';
import { closeHistory } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import { createToggleFormat, applyRunFormattingPatch, clearDirectRunFormatting, DEFAULT_TABLE_LOOK, displayedPageColor, characterBorderShown, paragraphFromAttrs, collectAnchors, setsAnchors, mapAnchors, storeAnchors, anchorsByTextblock, anchorStartNames, CHARACTER_BORDER } from 'ooxml-core/docx/ui';
import { resolveRunFormatting, overridesTableStyleFontSizeAndJustification, isStHighlightColor, DEFAULT_TABLE_BORDERS, parseLineSpacingValue, twipsAttr, resolveParagraphFormatting, effectiveTextScalePercent, isLigatures, signedTwips, halfPointsFromPoints } from 'ooxml-core/docx';
import { cssFontStack } from 'ooxml-core/docx/layout';

var MAX_BOOKMARK_LENGTH = 40;
function bookmarkNameProblem(name) {
  return name ? /^\p{L}/u.test(name) ? /^[\p{L}\p{N}_]+$/u.test(name) ? [...name].length > MAX_BOOKMARK_LENGTH ? "length" : null : "characters" : "start" : "empty";
}
var isHidden = (name) => name.startsWith("_"), sameName = (a, b) => a.toLocaleLowerCase() === b.toLocaleLowerCase();
function allAnchors(doc) {
  let anchors = collectAnchors(doc, BOOKMARK_ANCHORS), named = new Set(anchors.map((anchor) => anchor.name));
  return doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    for (let name of node.attrs.bookmarks ?? [])
      named.has(name) || (named.add(name), anchors.push(
        { name, edge: "start", offset: 0, pos: pos + 1 },
        { name, edge: "end", offset: node.content.size, pos: pos + 1 + node.content.size }
      ));
    return false;
  }), anchors;
}
function bookmarkRanges(doc) {
  let anchors = allAnchors(doc), ends = /* @__PURE__ */ new Map();
  for (let anchor of anchors) anchor.edge === "end" && ends.set(anchor.name, anchor.pos);
  let ranges = [];
  for (let anchor of anchors) {
    if (anchor.edge !== "start") continue;
    let end = ends.get(anchor.name) ?? doc.resolve(anchor.pos).end();
    ranges.push({ name: anchor.name, from: anchor.pos, to: Math.max(anchor.pos, end) });
  }
  return ranges.sort((a, b) => a.from - b.from || a.to - b.to);
}
function store(tr, anchors) {
  return storeAnchors(tr, BOOKMARK_ANCHORS, anchorsByTextblock(tr.doc, anchors), (list) => ({
    bookmarks: anchorStartNames(list)
  }));
}
function currentAnchors(tr) {
  return !tr.docChanged || setsAnchors(tr, BOOKMARK_ANCHORS) ? allAnchors(tr.doc) : mapAnchors(allAnchors(tr.before), tr.mapping.maps);
}
function setBookmark(tr, name, from, to = from) {
  let kept = currentAnchors(tr).filter((anchor) => !sameName(anchor.name, name));
  return store(tr, [
    ...kept,
    { name, edge: "start", offset: 0, pos: Math.min(from, to) },
    { name, edge: "end", offset: 0, pos: Math.max(from, to) }
  ]);
}
function listBookmarks(view, { order = "location", hidden = false } = {}) {
  let names = bookmarkRanges(view.state.doc).map((range) => range.name).filter((name) => hidden || !isHidden(name));
  return order === "name" ? names.sort((a, b) => a.localeCompare(b)) : names;
}
function addBookmark(view, name) {
  if (!view.editable) return "unavailable";
  let problem = bookmarkNameProblem(name);
  if (problem) return problem;
  let { from, to, $from } = view.state.selection;
  if (!$from.parent.isTextblock && !view.state.doc.resolve(to).parent.isTextblock)
    return "unavailable";
  let existing = bookmarkRanges(view.state.doc).some((range) => sameName(range.name, name));
  return view.dispatch(closeHistory(setBookmark(view.state.tr, name, from, to))), existing ? "moved" : "added";
}
function deleteBookmark(view, name) {
  if (!view.editable) return false;
  let anchors = allAnchors(view.state.doc);
  if (!anchors.some((anchor) => anchor.name === name)) return false;
  let kept = anchors.filter((anchor) => anchor.name !== name);
  return view.dispatch(closeHistory(store(view.state.tr, kept))), true;
}
function goToBookmark(view, name) {
  let range = bookmarkRanges(view.state.doc).find((item) => item.name === name);
  if (!range) return false;
  let { doc } = view.state, selection = range.from === range.to ? TextSelection.near(doc.resolve(range.from)) : TextSelection.between(doc.resolve(range.from), doc.resolve(range.to));
  return view.dispatch(view.state.tr.setSelection(selection).scrollIntoView()), view.focus(), true;
}
var DEFAULT_FAMILY = "Calibri", DEFAULT_SIZE = 11;
function effectiveFont(state, text, paragraph, pos) {
  let model = styleModelOf(state), run = runOf(text);
  if (!run || !model) {
    let font = text.marks.find((mark) => mark.type === schema.marks.font);
    return {
      family: String(run?.fontFamily ?? font?.attrs.family ?? DEFAULT_FAMILY),
      size: Number(run?.fontSize ?? font?.attrs.size ?? DEFAULT_SIZE)
    };
  }
  let tableStyleRun = tableStyleAt(state.doc, pos, model)?.run, resolved = resolveRunFormatting(run, {
    runCatalog: model.characterStyles,
    paragraphCatalog: model.paragraphStyles,
    paragraphStyleId: paragraph.attrs.style || void 0,
    ...tableStyleRun && { tableStyleRun },
    overrideTableStyleFontSizeAndJustification: overridesTableStyleFontSizeAndJustification(model)
  });
  return {
    family: themeFontOf(resolved, model.theme) ?? resolved.fontFamily ?? DEFAULT_FAMILY,
    size: resolved.fontSize ?? DEFAULT_SIZE
  };
}
function syncFontControls(toolbar, state) {
  let families = /* @__PURE__ */ new Set(), sizes = /* @__PURE__ */ new Set(), add = (text, paragraph, pos) => {
    let { family: family2, size: size2 } = effectiveFont(state, text, paragraph, pos);
    families.add(family2), sizes.add(size2);
  }, { selection, doc } = state;
  if (selection.empty) {
    let marks = state.storedMarks ?? selection.$from.marks();
    add(schema.text("x", marks), selection.$from.parent, selection.$from.pos);
  } else {
    let found = false;
    for (let { $from, $to } of selection.ranges)
      doc.nodesBetween($from.pos, $to.pos, (node, pos, parent) => {
        !node.isInline || node.type.name === "equation" || !parent || (found = true, add(node, parent, pos));
      });
    found || add(schema.text("x", selection.$from.marks()), selection.$from.parent, selection.$from.pos);
  }
  let family = findLocalizedControl(toolbar, "Font family"), size = findLocalizedControl(toolbar, "Font size");
  family?.comboItems && setComboValue(family, families.size === 1 ? [...families][0] ?? null : null), size?.comboItems && setComboValue(size, sizes.size === 1 ? String([...sizes][0]) : null);
}
function selectionScript(state) {
  let model = styleModelOf(state), values = /* @__PURE__ */ new Set(), add = (text, paragraph) => {
    let run = runOf(text), align = run && model ? resolveRunFormatting(run, {
      runCatalog: model.characterStyles,
      paragraphCatalog: model.paragraphStyles,
      paragraphStyleId: paragraph.attrs.style || void 0
    }).verticalAlign : run?.verticalAlign;
    values.add(align === "superscript" || align === "subscript" ? align : "none");
  };
  return state.selection.empty || state.doc.nodesBetween(state.selection.from, state.selection.to, (node, _pos, parent) => {
    node.isInline && node.type.name !== "equation" && parent && add(node, parent);
  }), values.size || add(
    schema.text("x", state.storedMarks ?? state.selection.$from.marks()),
    state.selection.$from.parent
  ), values.size === 1 ? [...values][0] : null;
}
function applyHighlight(view, color) {
  isStHighlightColor(color) && applyRunFormattingPatch({ highlight: color === "none" ? void 0 : color })(
    view.state,
    view.dispatch,
    view
  );
}
function toggleVerticalAlign(view, value) {
  applyVerticalAlign(view, selectionScript(view.state) === value ? "baseline" : value);
}
function applyVerticalAlign(view, value) {
  applyRunFormattingPatch({ verticalAlign: value })(view.state, view.dispatch, view);
}
function applyFont(view, key, value) {
  let patch = key === "family" ? { fontFamily: value } : key === "size" ? { fontSize: Number(value) } : { color: value, colorTheme: void 0 };
  applyRunFormattingPatch(patch)(view.state, view.dispatch, view);
}
function applyFontColor(view, value, theme) {
  applyRunFormattingPatch({ color: value, colorTheme: theme })(view.state, view.dispatch, view);
}
function applyUnderlineColor(view, value, theme) {
  let color = /^#[0-9a-f]{6}$/i.test(value) ? value.toUpperCase() : void 0;
  applyRunFormattingPatch({
    underlineColor: color,
    underlineColorTheme: color ? theme : void 0
  })(view.state, view.dispatch, view);
}
function clearFormatting(view) {
  clearDirectRunFormatting(view.state, view.dispatch, view);
}
var tableId = 0, MAX_TABLE_ROWS = 100, MAX_TABLE_COLUMNS = 20, clampSize = (value, max) => Number.isFinite(value) ? Math.min(max, Math.max(1, Math.floor(value))) : 2;
function insertTable(view, idGenerator, size = {}) {
  let rowCount = clampSize(size.rows, MAX_TABLE_ROWS), columnCount = clampSize(size.columns, MAX_TABLE_COLUMNS), ids = /* @__PURE__ */ new Set();
  view.state.doc.descendants((node) => {
    typeof node.attrs.id == "string" && node.attrs.id && ids.add(node.attrs.id);
  });
  let nextId = (kind) => {
    let candidate = "";
    do
      candidate = idGenerator ? idGenerator(kind) : `dve-${kind}-${++tableId}`;
    while (ids.has(candidate));
    return ids.add(candidate), candidate;
  }, paragraph = () => schema.nodes.paragraph.create({ id: nextId("cell") }), table = schema.nodes.table.create(
    {
      id: nextId("table"),
      borders: JSON.stringify(DEFAULT_TABLE_BORDERS),
      starterGrid: true,
      tablePropertiesKnown: true,
      tableLook: DEFAULT_TABLE_LOOK
    },
    Array.from(
      { length: rowCount },
      () => schema.nodes.tableRow.create(
        null,
        Array.from({ length: columnCount }, () => schema.nodes.tableCell.create(null, paragraph()))
      )
    )
  );
  dispatchTableEdit(view, view.state.tr.replaceSelectionWith(table).scrollIntoView());
}
function updateParagraphs(view, key, value) {
  let { state } = view;
  if (key === "lineSpacing") {
    if (value !== "inherit" && !parseLineSpacingValue(value)) return;
  } else if (key !== "indent" && value !== "inherit" && (!Number.isFinite(Number(value)) || Number(value) < 0))
    return;
  let positions = [];
  state.doc.nodesBetween(state.selection.from, state.selection.to, (node, pos) => {
    node.type.name === "paragraph" && positions.push(pos);
  }), !positions.length && state.selection.$from.parent.type.name === "paragraph" && positions.push(state.selection.$from.before());
  let transaction = state.tr;
  for (let pos of positions) {
    let node = transaction.doc.nodeAt(pos);
    if (node)
      if (key === "indent") {
        let attr = node.attrs.indentStartTwips != null ? "indentStartTwips" : "indentLeftTwips", current = Number(node.attrs[attr] ?? 0), next = Math.max(0, current + (value === "increase" ? 360 : -360));
        transaction = transaction.setNodeMarkup(pos, void 0, {
          ...node.attrs,
          [attr]: next
        });
      } else if (key === "spacingAfter")
        transaction = transaction.setNodeMarkup(pos, void 0, {
          ...node.attrs,
          spacingAfterTwips: value === "inherit" ? null : twipsAttr(Number(value)) ?? null
        });
      else if (key === "spacingBefore")
        transaction = transaction.setNodeMarkup(pos, void 0, {
          ...node.attrs,
          spacingBeforeTwips: value === "inherit" ? null : twipsAttr(Number(value)) ?? null
        });
      else {
        let lineSpacing = value === "inherit" ? null : parseLineSpacingValue(value);
        transaction = transaction.setNodeMarkup(pos, void 0, {
          ...node.attrs,
          lineSpacingTwips: lineSpacing?.twips ?? null,
          lineSpacingRule: lineSpacing?.rule ?? null
        });
      }
  }
  transaction.docChanged && view.dispatch(closeHistory(transaction).scrollIntoView());
}
function applyPageStyles(paper, model, zoom) {
  let page = model.page, defaults = model.characterStyles?.docDefaults, family = defaults && (themeFontOf(defaults, model.theme) ?? defaults.fontFamily);
  paper.style.fontFamily = family ? cssFontStack(family, model.fontFallbacks?.get(family.toLowerCase())) : "", paper.style.width = `${page.width}px`, paper.style.minHeight = `${page.height}px`, paper.style.padding = `${page.marginTop}px ${page.marginRight}px ${page.marginBottom}px ${page.marginLeft}px`;
  for (let [name, value] of [
    ["--dve-page-width", page.width],
    ["--dve-margin-left", page.marginLeft],
    ["--dve-margin-right", page.marginRight],
    ["--dve-margin-top", page.marginTop],
    ["--dve-margin-bottom", page.marginBottom],
    ["--dve-page-height", page.height]
  ])
    paper.style.setProperty(name, `${value}px`);
  paper.style.transform = "none", paper.style.setProperty("--dve-zoom", String(zoom)), paper.parentElement?.style.setProperty("--dve-zoom", String(zoom));
  let pageColor = displayedPageColor(model);
  pageColor ? paper.style.setProperty("--dve-page-color", `#${pageColor}`) : paper.style.removeProperty("--dve-page-color"), paper.style.hyphens = model.autoHyphenation ? "auto" : "";
}
var toggleFormat = createToggleFormat(schema, styleModelOf);

// src/docx/font-format-batch.ts
function batchFontFormat(view, apply) {
  let state = view.state, combined = state.tr, scroll = false, dispatch = (transaction) => {
    for (let step of transaction.steps) combined.step(step);
    state = state.apply(transaction), scroll ||= transaction.scrolledIntoView;
  }, draft = new Proxy(view, {
    get(target, key) {
      return key === "state" ? state : key === "dispatch" ? dispatch : Reflect.get(target, key, target);
    }
  });
  apply(draft), combined.setSelection(state.selection.getBookmark().resolve(combined.doc)).setStoredMarks(state.storedMarks), scroll && combined.scrollIntoView(), (combined.steps.length || combined.storedMarksSet) && view.dispatch(combined);
}
var FIELDS = [
  "family",
  "size",
  "color",
  "bold",
  "italic",
  "underline",
  "underlineColor",
  "strike",
  "doubleStrike",
  "script",
  "smallCaps",
  "caps",
  "hidden",
  "spacing",
  "scale",
  "position",
  "kerning",
  "ligatures"
];
function underlineKind(resolved) {
  if (!resolved.underline) return "none";
  let style = resolved.underlineStyle ?? "";
  return /double/i.test(style) ? "double" : /dot/i.test(style) ? "dotted" : /dash/i.test(style) ? "dash" : /wav/i.test(style) ? "wave" : "single";
}
function resolvedOf(state, text, paragraph) {
  let model = styleModelOf(state), run = runOf(text);
  return run && model ? resolveRunFormatting(run, {
    runCatalog: model.characterStyles,
    paragraphCatalog: model.paragraphStyles,
    paragraphStyleId: paragraph.attrs.style || void 0
  }) : run ?? {};
}
function formatOf(state, text, paragraph, pos) {
  let resolved = resolvedOf(state, text, paragraph), { family, size } = effectiveFont(state, text, paragraph, pos);
  return {
    family,
    size,
    color: resolved.color && /^#[0-9a-f]{6}$/i.test(resolved.color) ? resolved.color : "#000000",
    bold: !!resolved.bold,
    italic: !!resolved.italic,
    underline: underlineKind(resolved),
    underlineColor: resolved.underlineColor && /^#[0-9a-f]{6}$/i.test(resolved.underlineColor) ? resolved.underlineColor : null,
    strike: !!resolved.strike,
    doubleStrike: !!resolved.doubleStrike,
    script: resolved.verticalAlign === "superscript" || resolved.verticalAlign === "subscript" ? resolved.verticalAlign : "none",
    smallCaps: !!resolved.smallCaps,
    caps: !!resolved.caps,
    hidden: !!resolved.vanish,
    spacing: (resolved.characterSpacingTwips ?? 0) / 20,
    scale: effectiveTextScalePercent(resolved.textScalePercent),
    position: (resolved.positionHalfPoints ?? 0) / 2,
    kerning: (resolved.kerningHalfPoints ?? 0) / 2,
    ligatures: resolved.ligatures ?? "none"
  };
}
function piecesOf(state, selection = state.selection) {
  let { doc } = state, pieces = [], { $from } = selection;
  if (selection.empty) {
    let marks = selection === state.selection ? state.storedMarks ?? $from.marks() : $from.marks();
    return [{ node: schema.text("x", marks), parent: $from.parent, pos: $from.pos }];
  }
  for (let { $from: start, $to } of selection.ranges)
    doc.nodesBetween(start.pos, $to.pos, (node, pos, parent) => {
      node.isInline && node.type.name !== "equation" && parent && pieces.push({ node, parent, pos });
    });
  return pieces.length || pieces.push({ node: schema.text("x", $from.marks()), parent: $from.parent, pos: $from.pos }), pieces;
}
function formatsOf(state, selection = state.selection) {
  return piecesOf(state, selection).map(
    ({ node, parent, pos }) => formatOf(state, node, parent, pos)
  );
}
function readFontFormat(state, selection = state.selection) {
  let formats = formatsOf(state, selection), result = {};
  for (let field of FIELDS) {
    let first = formats[0]?.[field];
    result[field] = formats.every((format) => format[field] === first) ? first : null;
  }
  return result;
}
function shows(state, key) {
  let values = formatsOf(state).map(
    (format) => key === "underline" ? format.underline !== "none" : format[key]
  );
  return values.every(Boolean) ? true : values.some(Boolean) ? null : false;
}
function setToggle(view, key, desired) {
  for (let attempt = 0; attempt < 2; attempt++) {
    if (shows(view.state, key) === desired) return;
    toggleFormat(key)(view.state, view.dispatch, view);
  }
}
function patchExtraProps(view, patch) {
  applyRunFormattingPatch(patch)(view.state, view.dispatch, view);
}
function applyFontFormat(view, changes) {
  view.editable && batchFontFormat(view, (draft) => applyFontFields(draft, changes));
}
function applyFontFields(view, changes) {
  changes.family !== void 0 && applyFont(view, "family", changes.family), changes.size !== void 0 && applyFont(view, "size", String(changes.size)), changes.color !== void 0 && (changes.colorTheme ? applyFontColor(view, changes.color, changes.colorTheme) : applyFont(view, "color", changes.color)), changes.bold !== void 0 && setToggle(view, "bold", changes.bold), changes.italic !== void 0 && setToggle(view, "italic", changes.italic), changes.strike !== void 0 && setToggle(view, "strike", changes.strike), changes.underline !== void 0 && (setToggle(view, "underline", changes.underline !== "none"), patchExtraProps(view, {
    underlineStyle: changes.underline === "none" || changes.underline === "single" ? void 0 : changes.underline
  })), changes.script !== void 0 && readFontFormat(view.state).script !== changes.script && applyVerticalAlign(view, changes.script === "none" ? "baseline" : changes.script);
  let extras = {};
  isLigatures(changes.ligatures) && (extras.ligatures = changes.ligatures), changes.underlineColor !== void 0 && (extras.underlineColor = changes.underlineColor ?? void 0, extras.underlineColorTheme = changes.underlineColor ? changes.underlineColorTheme : void 0), changes.doubleStrike !== void 0 && (extras.doubleStrike = changes.doubleStrike), changes.smallCaps !== void 0 && (extras.smallCaps = changes.smallCaps), changes.caps !== void 0 && (extras.caps = changes.caps), changes.hidden !== void 0 && (extras.vanish = changes.hidden), changes.spacing !== void 0 && Number.isFinite(changes.spacing) && (extras.characterSpacingTwips = signedTwips(Math.round(changes.spacing * 20))), changes.scale !== void 0 && Number.isInteger(changes.scale) && changes.scale >= 0 && changes.scale <= 600 && (extras.textScalePercent = changes.scale), changes.position !== void 0 && Number.isFinite(changes.position) && (extras.positionHalfPoints = halfPointsFromPoints(changes.position)), changes.kerning !== void 0 && Number.isFinite(changes.kerning) && changes.kerning >= 0 && (extras.kerningHalfPoints = halfPointsFromPoints(changes.kerning)), Object.keys(extras).length && patchExtraProps(view, extras);
}
function characterBorderState(state) {
  let shown = piecesOf(state).map(
    ({ node, parent }) => characterBorderShown(resolvedOf(state, node, parent).textBorder)
  );
  return shown.every(Boolean) ? true : shown.some(Boolean) ? null : false;
}
function toggleCharacterBorder(view) {
  view.editable && batchFontFormat(view, (draft) => {
    if (characterBorderState(draft.state) !== true) {
      patchExtraProps(draft, { textBorder: { ...CHARACTER_BORDER } });
      return;
    }
    patchExtraProps(draft, { textBorder: void 0 }), characterBorderState(draft.state) !== false && patchExtraProps(draft, { textBorder: { style: "none" } });
  });
}
var FIELDS2 = [
  "align",
  "leftInches",
  "rightInches",
  "special",
  "specialInches",
  "beforePt",
  "afterPt",
  "lineRule",
  "lineAt",
  "contextualSpacing",
  "widowControl",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "suppressLineNumbers"
], TWIPS_PER_INCH = 1440, num = (value) => typeof value == "number" && Number.isFinite(value) ? value : 0;
function resolvedAttrs(attrs, model, tableParagraph) {
  let direct = Object.fromEntries(
    Object.entries(attrs).filter(
      ([key, value]) => value != null && (key !== "style" || value !== "")
    )
  ), catalog = model?.paragraphStyles;
  return !catalog && !tableParagraph ? direct : {
    ...direct,
    ...resolveParagraphFormatting(
      paragraphFromAttrs(direct, String(direct.id ?? ""), []),
      catalog,
      tableParagraph,
      model ? overridesTableStyleFontSizeAndJustification(model) : void 0
    )
  };
}
function paragraphFormatOf(attrs) {
  let align = attrs.align, firstLine = num(attrs.firstLineTwips), hanging = num(attrs.hangingTwips), rule = attrs.lineSpacingRule, twips2 = num(attrs.lineSpacingTwips) || 240, lineRule = "single", lineAt = 1;
  return rule === "exact" || rule === "atLeast" ? (lineRule = rule === "exact" ? "exactly" : "atLeast", lineAt = twips2 / 20) : twips2 === 240 ? lineRule = "single" : twips2 === 360 ? lineRule = "oneAndHalf" : twips2 === 480 ? lineRule = "double" : (lineRule = "multiple", lineAt = twips2 / 240), {
    align: align === "center" || align === "right" || align === "justify" ? align : attrs.direction === "rtl" && align !== "left" ? "right" : "left",
    leftInches: num(attrs.indentStartTwips ?? attrs.indentLeftTwips) / TWIPS_PER_INCH,
    rightInches: num(attrs.indentEndTwips ?? attrs.indentRightTwips) / TWIPS_PER_INCH,
    special: hanging > 0 ? "hanging" : firstLine > 0 ? "firstLine" : "none",
    specialInches: (hanging || firstLine) / TWIPS_PER_INCH,
    beforePt: num(attrs.spacingBeforeTwips) / 20,
    afterPt: num(attrs.spacingAfterTwips) / 20,
    lineRule,
    lineAt,
    contextualSpacing: attrs.contextualSpacing === true,
    widowControl: attrs.widowControl !== false,
    keepNext: attrs.keepNext === true,
    keepLines: attrs.keepLines === true,
    pageBreakBefore: attrs.pageBreakBefore === true,
    suppressLineNumbers: attrs.suppressLineNumbers === true
  };
}
function selectedParagraphs(state) {
  let found = /* @__PURE__ */ new Map();
  for (let { $from, $to } of state.selection.ranges)
    $from.parent.type.name === "paragraph" && found.set($from.before(), $from.parent), state.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
      node.type.name === "paragraph" && found.set(pos, node);
    });
  return found;
}
function readParagraphFormat(state, model) {
  let formats = [...selectedParagraphs(state)].map(
    ([pos, node]) => paragraphFormatOf(
      resolvedAttrs(node.attrs, model, tableStyleAt(state.doc, pos, model)?.paragraph)
    )
  ), result = {};
  for (let field of FIELDS2) {
    let first = formats[0]?.[field];
    result[field] = formats.every((format) => format[field] === first) ? first : null;
  }
  return result;
}
var twips = (value, perUnit) => Math.max(0, Math.round(value * perUnit));
function paragraphAttrChanges(node, changes) {
  let out = {};
  if (changes.align !== void 0 && (out.align = out.justification = changes.align), changes.leftInches !== void 0 && (out[node.attrs.indentStartTwips != null ? "indentStartTwips" : "indentLeftTwips"] = twips(
    changes.leftInches,
    TWIPS_PER_INCH
  )), changes.rightInches !== void 0 && (out[node.attrs.indentEndTwips != null ? "indentEndTwips" : "indentRightTwips"] = twips(
    changes.rightInches,
    TWIPS_PER_INCH
  )), changes.special !== void 0 || changes.specialInches !== void 0) {
    let kind = changes.special ?? (num(node.attrs.hangingTwips) > 0 ? "hanging" : "firstLine"), by = twips(changes.specialInches ?? 0, TWIPS_PER_INCH);
    out.firstLineTwips = kind === "firstLine" ? by : null, out.hangingTwips = kind === "hanging" ? by : null;
  }
  if (changes.beforePt !== void 0 && (out.spacingBeforeTwips = twips(changes.beforePt, 20)), changes.afterPt !== void 0 && (out.spacingAfterTwips = twips(changes.afterPt, 20)), changes.lineRule !== void 0 || changes.lineAt !== void 0) {
    let rule = changes.lineRule ?? "multiple";
    rule === "atLeast" || rule === "exactly" ? (out.lineSpacingRule = rule === "exactly" ? "exact" : "atLeast", out.lineSpacingTwips = Math.max(20, twips(changes.lineAt ?? 12, 20))) : (out.lineSpacingRule = "auto", out.lineSpacingTwips = rule === "single" ? 240 : rule === "oneAndHalf" ? 360 : rule === "double" ? 480 : Math.max(24, twips(changes.lineAt ?? 1, 240)));
  }
  for (let key of [
    "contextualSpacing",
    "widowControl",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "suppressLineNumbers"
  ])
    changes[key] !== void 0 && (out[key] = changes[key]);
  return out;
}
function applyParagraphFormat(view, changes) {
  if (!view.editable) return false;
  let tr = view.state.tr;
  for (let [pos, node] of selectedParagraphs(view.state))
    for (let [attr, value] of Object.entries(paragraphAttrChanges(node, changes)))
      node.attrs[attr] !== value && (tr = tr.setNodeAttribute(pos, attr, value));
  return tr.docChanged ? (view.dispatch(closeHistory(tr).scrollIntoView()), true) : false;
}

export { MAX_BOOKMARK_LENGTH, MAX_TABLE_COLUMNS, MAX_TABLE_ROWS, addBookmark, applyFont, applyFontColor, applyFontFormat, applyHighlight, applyPageStyles, applyParagraphFormat, applyUnderlineColor, bookmarkNameProblem, bookmarkRanges, characterBorderState, clearFormatting, deleteBookmark, effectiveFont, goToBookmark, insertTable, listBookmarks, paragraphAttrChanges, paragraphFormatOf, readFontFormat, readParagraphFormat, resolvedAttrs, selectionScript, setBookmark, syncFontControls, toggleCharacterBorder, toggleFormat, toggleVerticalAlign, updateParagraphs };
