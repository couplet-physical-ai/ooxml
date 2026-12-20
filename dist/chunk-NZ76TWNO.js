import { tableBorderContext } from './chunk-BO7GNTYD.js';
import { runOf } from './chunk-JNQGRNCT.js';
import { runToInlineNodes } from './chunk-FU4VYB3J.js';
import { tableCells } from './chunk-MEMDL3FU.js';
import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import { schema } from './chunk-QGWYIPRI.js';
import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import { selectOf, textInput, numberInput, labelled, fieldset, row, dialogButton } from './chunk-YWXTCBDD.js';
import { emit } from './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import { resolveTableCellMargins, stylesForApply, styleCatalogsOf, allowedCharacterStyles, paragraphStyleId, editStyleCatalogs, styleDisplayName, stylesOf, isListedStyle, compareStylePriority, listedStyles, canBaseStyleOn } from 'ooxml-core/docx';
import { tableViewAttrs, tableCellViews, paragraphAttrs, marksForRun } from 'ooxml-core/docx/ui';
import { Selection, SelectionRange, Plugin, TextSelection } from 'prosemirror-state';
import { Slice, Fragment } from 'prosemirror-model';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { splitBlockAs } from 'prosemirror-commands';
import { closeHistory } from 'prosemirror-history';
import { twipsFromPoints } from 'ooxml-core/units';

function cellBookmark(ranges, anchor) {
  return {
    map(mapping) {
      let mapped = ranges.flatMap((range) => {
        let from = mapping.mapResult(range.from, 1), to = mapping.mapResult(range.to, -1);
        return from.deletedAcross || to.deletedAcross || from.pos > to.pos ? [] : [{ from: from.pos, to: to.pos }];
      });
      return cellBookmark(mapped, mapping.map(anchor));
    },
    resolve(doc) {
      return ranges.length ? fromRanges(
        ranges.map(({ from, to }) => new SelectionRange(doc.resolve(from), doc.resolve(to))),
        doc
      ) : Selection.near(doc.resolve(anchor));
    }
  };
}
var TableCellSelection = class _TableCellSelection extends Selection {
  visible = false;
  constructor(ranges, anchor, head) {
    super(anchor, head, ranges);
  }
  eq(other) {
    return other instanceof _TableCellSelection && this.ranges.length === other.ranges.length && this.ranges.every(
      (range, index) => range.$from.pos === other.ranges[index]?.$from.pos && range.$to.pos === other.ranges[index]?.$to.pos
    );
  }
  map(doc, mapping) {
    return this.getBookmark().map(mapping).resolve(doc);
  }
  getBookmark() {
    return cellBookmark(
      this.ranges.map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos })),
      this.anchor
    );
  }
  content() {
    let rows = /* @__PURE__ */ new Map(), table;
    for (let { $from } of this.ranges) {
      let depth = $from.depth;
      for (; depth > 2 && $from.node(depth).type.name !== "tableCell"; ) depth--;
      if ($from.node(depth).type.name !== "tableCell") return super.content();
      if (table ??= $from.node(depth - 2), $from.node(depth - 2) !== table) return super.content();
      let pos = $from.before(depth - 1), row2 = rows.get(pos);
      row2 || rows.set(pos, row2 = { node: $from.node(depth - 1), cells: [] });
      let cell = $from.node(depth);
      row2.cells.push(
        cell.type.create(
          { ...cell.attrs, colspan: 1, rowspan: 1, continueKeys: null },
          cell.content
        )
      );
    }
    if (!table) return Slice.empty;
    let content = [...rows.values()].map(
      ({ node, cells }) => node.copy(Fragment.fromArray(cells))
    );
    return new Slice(
      Fragment.from(table.type.create({ ...table.attrs, grid: null }, content)),
      0,
      0
    );
  }
  toJSON() {
    return {
      type: "dve-table-cells",
      ranges: this.ranges.map(({ $from, $to }) => [$from.pos, $to.pos])
    };
  }
  static fromJSON(doc, json) {
    let values = json && typeof json == "object" && "ranges" in json ? json.ranges : null;
    if (!Array.isArray(values) || !values.length || values.length > 1e4)
      throw new RangeError("Invalid table cell selection");
    let ranges = values.map((pair) => {
      if (!Array.isArray(pair) || pair.length !== 2 || !pair.every(Number.isSafeInteger) || pair[0] < 0 || pair[0] > pair[1] || pair[1] > doc.content.size)
        throw new RangeError("Invalid table cell range");
      return new SelectionRange(doc.resolve(pair[0]), doc.resolve(pair[1]));
    });
    return fromRanges(ranges, doc);
  }
};
Selection.jsonID("dve-table-cells", TableCellSelection);
function fromRanges(ranges, doc) {
  let first = ranges[0];
  return first ? new TableCellSelection(ranges, first.$from, first.$to) : Selection.atStart(doc);
}
function tableCellSelectionPlugin() {
  return new Plugin({
    props: {
      decorations({ selection, doc }) {
        if (!(selection instanceof TableCellSelection)) return null;
        let decorations = selection.ranges.flatMap(({ $from }) => {
          for (let depth = $from.depth; depth > 0; depth--)
            if ($from.node(depth).type.name === "tableCell")
              return [
                Decoration.node($from.before(depth), $from.after(depth), {
                  class: "dve-selected-table-cell"
                })
              ];
          return [];
        });
        return DecorationSet.create(doc, decorations);
      }
    }
  });
}

// src/docx/table-tab-edits.ts
function currentTable(model, context) {
  return model.blocks.find(
    (block) => block.type === "table" && block.id === context.node.attrs.id
  );
}
function patchTableNode(tr, pos, node, table, styles, theme) {
  let assign = (at, previous, attrs) => {
    for (let [key, value] of Object.entries(attrs))
      JSON.stringify(previous.attrs[key]) !== JSON.stringify(value) && tr.setNodeAttribute(at, key, value);
  };
  assign(pos, node, {
    ...tableViewAttrs(table, styles),
    tablePropertiesKnown: true,
    tableStyleId: table.style ?? "",
    tableLook: table.look ?? null,
    tableLayout: table.layout ?? null,
    grid: table.grid ? JSON.stringify(table.grid) : null,
    inheritedCellMargins: JSON.stringify(
      resolveTableCellMargins(table.style ? { style: table.style } : {}, styles)
    )
  });
  let views = tableCellViews(table, styles, theme);
  return node.forEach((row2, rowOffset, rowIndex) => {
    let rowPos = pos + 1 + rowOffset, properties = table.rowProperties?.[rowIndex] ?? null;
    assign(rowPos, row2, {
      properties,
      heightPx: properties?.heightTwips ? properties.heightTwips / 15 : null
    }), row2.forEach((cell, offset, column) => {
      let view = views[rowIndex]?.[column];
      view && assign(rowPos + 1 + offset, cell, {
        ...view.attrs,
        widthPercent: view.cell.widthPercent ?? null
      });
    });
  }), tr;
}
function selectTableParts(view, context, kind) {
  let { node, pos, top, firstColumn } = context, { doc } = view.state, ranges = tableCells(node, pos).filter(
    ({ row: row2, column }) => kind === "table" || kind === "row" && row2 === top || kind === "column" && column === firstColumn || kind === "cell" && row2 === top && column === firstColumn
  ).map(
    (cell) => new SelectionRange(
      Selection.near(doc.resolve(cell.pos + 1), 1).$from,
      Selection.near(doc.resolve(cell.pos + cell.node.nodeSize - 1), -1).$from
    )
  ), first = ranges[0], last = ranges.at(-1);
  if (!first || !last) return;
  let selection = kind === "column" ? fromRanges(ranges, doc) : TextSelection.between(first.$from, last.$to);
  view.dispatch(view.state.tr.setSelection(selection).scrollIntoView());
}
function alignTableCells(view, context, action) {
  let tr = view.state.tr;
  for (let cell of tableCells(context.node, context.pos))
    view.state.selection.ranges.some(
      ({ $from, $to }) => $from.pos < cell.pos + cell.node.nodeSize && $to.pos > cell.pos
    ) && (tr.setNodeAttribute(cell.pos, "verticalAlign", action.vertical), cell.node.forEach((child, offset) => {
      child.type.name === "paragraph" && (tr.setNodeAttribute(cell.pos + 1 + offset, "align", action.horizontal), tr.setNodeAttribute(cell.pos + 1 + offset, "justification", action.horizontal));
    }));
  dispatchTableEdit(view, tr);
}
function replaceTableWithText(view, context, paragraphs) {
  let originals = /* @__PURE__ */ new Map();
  context.node.descendants((node) => {
    node.type.name === "paragraph" && originals.set(String(node.attrs.id), node);
  });
  let nodes = paragraphs.map((paragraph) => {
    let original = originals.get(paragraph.id), content = paragraph.runs.flatMap((run) => runToInlineNodes(run));
    return schema.nodes.paragraph.create(original?.attrs ?? paragraphAttrs(paragraph), content);
  }), tr = view.state.tr.replaceWith(context.pos, context.pos + context.node.nodeSize, nodes);
  tr.setSelection(Selection.near(tr.doc.resolve(context.pos), 1)), dispatchTableEdit(view, tr.scrollIntoView());
}
function reorderTableRows(view, context, original, sorted) {
  let nodes = new Map(original.rows.map((row2, index) => [row2, context.node.child(index)])), rows = sorted.rows.flatMap((row2) => {
    let node = nodes.get(row2);
    return node ? [node] : [];
  });
  if (rows.length !== original.rows.length || rows.every((row2, index) => row2 === context.node.child(index)))
    return;
  let tr = view.state.tr.replaceWith(
    context.pos + 1,
    context.pos + context.node.nodeSize - 1,
    rows
  );
  tr.setSelection(Selection.near(tr.doc.resolve(context.pos + 1), 1)), dispatchTableEdit(view, tr.scrollIntoView());
}
function characterStyleAtSelection(view) {
  let { $from, from, empty } = view.state.selection, mark = (empty ? view.state.storedMarks ?? $from.marks() : view.state.doc.nodeAt(from)?.marks ?? $from.marks()).find((item) => item.type === schema.marks.characterStyle);
  return mark ? String(mark.attrs.id) : "";
}
function applyCharacterStyle(view, styleId, model) {
  let type = schema.marks.characterStyle, { from, to, empty } = view.state.selection, tr = view.state.tr, catalogs = model && styleId ? stylesForApply(styleCatalogsOf(model), model.latentStyles, styleId) : void 0;
  return catalogs && tr.setDocAttribute("styleCatalogs", catalogs), empty ? (tr.removeStoredMark(type), styleId && tr.addStoredMark(type.create({ id: styleId }))) : (tr.removeMark(from, to, type), styleId && tr.addMark(from, to, type.create({ id: styleId }))), view.dispatch(tr.scrollIntoView()), true;
}
function syncCharacterStylePicker(toolbar, view, model, locale) {
  let group = toolbar.querySelector("[data-paragraph-styles]")?.closest(".ribbon-group");
  if (!group) return;
  let select = group.querySelector("[data-character-styles]");
  select || (select = document.createElement("select"), select.dataset.characterStyles = "", select.dataset.action = "select", select.addEventListener(
    "change",
    () => emit(select, "ribbon-action", { type: "characterStyle", value: select.value })
  ), group.querySelector("[data-style-state]")?.append(select)), select.setAttribute("aria-label", translate(locale, "Character style"));
  let definitions = allowedCharacterStyles(model), selected = characterStyleAtSelection(view), options = [
    { id: "", name: translate(locale, "No character style") },
    ...definitions.map((style) => ({ id: style.id, name: style.name || style.id }))
  ];
  selected && !definitions.some((style) => style.id === selected) && options.push({ id: selected, name: selected }), select.replaceChildren(...options.map((style) => new Option(style.name, style.id))), select.value = selected, select.disabled = !view.editable || !definitions.length;
}

// src/docx/style-commands.ts
var RUN_FIELDS = [
  "bold",
  "italic",
  "fontFamily",
  "fontSize",
  "color",
  "fontTheme",
  "colorTheme"
], PARAGRAPH_FIELDS = [
  "align",
  "justification",
  "spacingBeforeTwips",
  "spacingAfterTwips",
  "lineSpacingTwips",
  "lineSpacingRule"
];
function runAtSelection(state) {
  let { $from, empty } = state.selection, selected = empty ? null : $from.nodeAfter;
  return runOf(selected ?? state.schema.text("x", state.storedMarks ?? $from.marks()));
}
function selectionStyle(view, model) {
  let { attrs } = view.state.selection.$from.parent, paragraphId = paragraphStyleId(model, attrs.style || void 0), characterId = characterStyleAtSelection(view), run = runAtSelection(view.state), { bold, italic, fontFamily, fontSize, color, fontTheme, colorTheme } = run ?? {}, runFormatting = {
    ...bold !== void 0 && { bold },
    ...italic !== void 0 && { italic },
    ...fontFamily !== void 0 && { fontFamily },
    ...fontSize !== void 0 && { fontSize },
    ...color !== void 0 && { color },
    ...fontTheme !== void 0 && { fontTheme },
    ...colorTheme !== void 0 && { colorTheme }
  }, paragraphFormatting = {
    ...attrs.align != null && { align: attrs.align },
    ...attrs.justification != null && { justification: attrs.justification },
    ...attrs.spacingBeforeTwips != null && { spacingBeforeTwips: attrs.spacingBeforeTwips },
    ...attrs.spacingAfterTwips != null && { spacingAfterTwips: attrs.spacingAfterTwips },
    ...attrs.lineSpacingTwips != null && { lineSpacingTwips: attrs.lineSpacingTwips },
    ...attrs.lineSpacingRule != null && { lineSpacingRule: attrs.lineSpacingRule }
  }, table = tableBorderContext(view.state), tableId = table ? view.state.doc.nodeAt(table.tablePos)?.attrs.tableStyleId ?? "" : "";
  return { runFormatting, paragraphFormatting, paragraphId, characterId, tableId };
}
function commitStyleEdit(view, model, edit) {
  if (!view.editable || model.protection?.enforced) return false;
  let result = editStyleCatalogs(styleCatalogsOf(model), edit);
  if (!result) return false;
  let { id, catalogs, linkedId } = result, { state } = view, { from, to, empty } = state.selection, tr = state.tr.setDocAttribute("styleCatalogs", catalogs);
  if (edit.id === void 0) {
    let sample = selectionStyle(view, model), char = edit.kind === "character" ? id : edit.kind === "linked" && !empty && state.selection.$from.sameParent(state.selection.$to) && (state.selection.$from.parentOffset !== 0 || state.selection.$to.parentOffset !== state.selection.$to.parent.content.size) ? linkedId : void 0;
    if (char) {
      let mark = state.schema.marks.characterStyle;
      if (!mark) return false;
      empty ? tr.addStoredMark(mark.create({ id: char })) : (moveSelectionFormatting(tr, from, to, sample.runFormatting), tr.removeMark(from, to, mark), tr.addMark(from, to, mark.create({ id: char })));
    } else if (edit.kind === "table") {
      let table = tableBorderContext(state);
      table && tr.setNodeAttribute(table.tablePos, "tableStyleId", id);
    } else (edit.kind === "paragraph" || edit.kind === "linked") && state.doc.nodesBetween(from, to, (node, pos) => {
      if (node.type.name === "paragraph") {
        tr.setNodeAttribute(pos, "style", id);
        for (let key of PARAGRAPH_FIELDS)
          sample.paragraphFormatting[key] !== void 0 && node.attrs[key] === sample.paragraphFormatting[key] && tr.setNodeAttribute(pos, key, null);
        moveSelectionFormatting(tr, pos + 1, pos + node.nodeSize - 1, sample.runFormatting);
      }
    });
  }
  return view.dispatch(closeHistory(tr).scrollIntoView()), true;
}
function moveSelectionFormatting(tr, from, to, sample) {
  tr.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) return;
    let run = runOf(node);
    if (!run) return;
    let changed = false;
    for (let key of RUN_FIELDS)
      sample[key] === void 0 || JSON.stringify(run[key]) !== JSON.stringify(sample[key]) || (delete run[key], changed = true);
    if (!changed) return;
    let start = Math.max(from, pos), end = Math.min(to, pos + node.nodeSize), formattingMark = (name) => ["bold", "italic", "font", "runProperties"].includes(name);
    for (let mark of node.marks)
      formattingMark(mark.type.name) && tr.removeMark(start, end, mark);
    for (let mark of marksForRun(run, node.type.schema))
      formattingMark(mark.type.name) && tr.addMark(start, end, mark);
  });
}
function splitWithFollowingStyle(getModel) {
  return (state, dispatch, view) => {
    let { $from, empty } = state.selection;
    if (!empty || $from.parent.type.name !== "paragraph" || $from.parentOffset !== $from.parent.content.size)
      return false;
    let model = getModel(), styles = model.paragraphStyles?.styles, style = paragraphStyleId(model, $from.parent.attrs.style || void 0), next = style && styles?.[style]?.next;
    return !next || !Object.hasOwn(styles ?? {}, next) || $from.parent.attrs.numId != null ? false : splitBlockAs((node) => ({ type: node.type, attrs: { style: next } }))(
      state,
      dispatch,
      view
    );
  };
}
var numbered = (english, prefix) => Object.fromEntries(
  Array.from({ length: 9 }, (_, index) => [`${english} ${index + 1}`, `${prefix} ${index + 1}`])
), NAMES = {
  fr: {
    normal: "Normal",
    "no spacing": "Sans interligne",
    title: "Titre",
    subtitle: "Sous-titre",
    ...numbered("heading", "Titre"),
    "subtle emphasis": "Emphase p\xE2le",
    emphasis: "Accentuation",
    "intense emphasis": "Emphase intense",
    strong: "\xC9lev\xE9",
    quote: "Citation",
    "intense quote": "Citation intense",
    "subtle reference": "R\xE9f\xE9rence p\xE2le",
    "intense reference": "R\xE9f\xE9rence intense",
    "book title": "Titre du livre",
    "list paragraph": "Paragraphe de liste",
    header: "En-t\xEAte",
    footer: "Pied de page",
    caption: "L\xE9gende",
    hyperlink: "Lien hypertexte",
    "footnote text": "Note de bas de page",
    "toc heading": "En-t\xEAte de table des mati\xE8res",
    ...numbered("toc", "TM"),
    "table grid": "Grille du tableau"
  },
  de: {
    normal: "Standard",
    "no spacing": "Kein Leerraum",
    title: "Titel",
    subtitle: "Untertitel",
    ...numbered("heading", "\xDCberschrift"),
    "subtle emphasis": "Schwache Hervorhebung",
    emphasis: "Hervorhebung",
    "intense emphasis": "Intensive Hervorhebung",
    strong: "Fett",
    quote: "Zitat",
    "intense quote": "Intensives Zitat",
    "subtle reference": "Schwacher Verweis",
    "intense reference": "Intensiver Verweis",
    "book title": "Buchtitel",
    "list paragraph": "Listenabsatz",
    header: "Kopfzeile",
    footer: "Fu\xDFzeile",
    caption: "Beschriftung",
    hyperlink: "Hyperlink",
    "footnote text": "Fu\xDFnotentext",
    "toc heading": "Inhaltsverzeichnis\xFCberschrift",
    ...numbered("toc", "Verzeichnis"),
    "table grid": "Tabellenraster"
  },
  es: {
    normal: "Normal",
    "no spacing": "Sin espaciado",
    title: "T\xEDtulo",
    subtitle: "Subt\xEDtulo",
    ...numbered("heading", "T\xEDtulo"),
    "subtle emphasis": "\xC9nfasis sutil",
    emphasis: "\xC9nfasis",
    "intense emphasis": "\xC9nfasis intenso",
    strong: "Texto en negrita",
    quote: "Cita",
    "intense quote": "Cita destacada",
    "subtle reference": "Referencia sutil",
    "intense reference": "Referencia intensa",
    "book title": "T\xEDtulo del libro",
    "list paragraph": "P\xE1rrafo de lista",
    header: "Encabezado",
    footer: "Pie de p\xE1gina",
    caption: "Descripci\xF3n",
    hyperlink: "Hiperv\xEDnculo",
    "footnote text": "Texto nota pie",
    ...numbered("toc", "TDC"),
    "table grid": "Tabla con cuadr\xEDcula"
  },
  "zh-CN": {
    normal: "\u6B63\u6587",
    "no spacing": "\u65E0\u95F4\u9694",
    title: "\u6807\u9898",
    subtitle: "\u526F\u6807\u9898",
    ...numbered("heading", "\u6807\u9898"),
    "subtle emphasis": "\u4E0D\u660E\u663E\u5F3A\u8C03",
    emphasis: "\u5F3A\u8C03",
    "intense emphasis": "\u660E\u663E\u5F3A\u8C03",
    strong: "\u8981\u70B9",
    quote: "\u5F15\u7528",
    "intense quote": "\u660E\u663E\u5F15\u7528",
    "subtle reference": "\u4E0D\u660E\u663E\u53C2\u8003",
    "intense reference": "\u660E\u663E\u53C2\u8003",
    "book title": "\u4E66\u7C4D\u6807\u9898",
    "list paragraph": "\u5217\u8868\u6BB5\u843D",
    header: "\u9875\u7709",
    footer: "\u9875\u811A",
    caption: "\u9898\u6CE8",
    hyperlink: "\u8D85\u94FE\u63A5",
    "footnote text": "\u811A\u6CE8\u6587\u672C",
    ...numbered("toc", "\u76EE\u5F55"),
    "table grid": "\u7F51\u683C\u578B"
  }
};
function builtinStyleLabel(style, locale) {
  return style.customStyle ? void 0 : NAMES[locale]?.[(style.name || style.id).toLowerCase()];
}
function localizedStyleName(style, locale) {
  let localized = builtinStyleLabel(style, locale);
  return localized ? style.aliases ? `${localized},${style.aliases}` : localized : styleDisplayName(style);
}
var KINDS = [
  ["paragraph", "Paragraph"],
  ["character", "Character style"],
  ["linked", "Linked style"],
  ["table", "Table"]
], ALIGNMENTS = [
  ["", "styles.inherit"],
  ["left", "Left"],
  ["center", "Center"],
  ["right", "Right"],
  ["justify", "Justified"]
], TOGGLES = [
  ["", "styles.inherit"],
  ["on", "On"],
  ["off", "Off"]
], kindOf = (value) => KINDS.find(([kind]) => kind === value)?.[0] ?? "paragraph";
function createStyleDialog(options) {
  let { model, selection, locale, modify, submit, tableOnly } = options, dialog = createDialogShell(
    tableOnly ? modify ? "Modify Table Style" : "New Table Style" : modify ? "Modify Style" : "Create a Style",
    "dve-format-dialog dve-style-dialog"
  ), chosen = selectOf([]), name = textInput();
  name.maxLength = 253;
  let type = selectOf(KINDS);
  type.disabled = modify || !!tableOnly, tableOnly && (type.value = "table");
  let basedOn = selectOf([]), following = selectOf([]), family = textInput(), size = numberInput(1, 1638, 0.5), bold = selectOf(TOGGLES), italic = selectOf(TOGGLES), align = selectOf(ALIGNMENTS), before = numberInput(0, 1584, 0.05), after = numberInput(0, 1584, 0.05), nextRow = labelled("Style for following paragraph", following), alignment = fieldset(
    "Paragraph",
    labelled("Alignment", align),
    row(labelled("Before", before), labelled("After", after))
  ), error = document.createElement("p");
  error.setAttribute("role", "alert"), error.hidden = true, error.textContent = "Enter a style name and valid formatting.";
  let ok = dialogButton("OK", true), cancel = dialogButton("Cancel");
  dialog.append(
    ...modify ? [labelled("Styles", chosen)] : [],
    row(labelled("Style name", name), labelled("Style type", type)),
    labelled("Based on", basedOn),
    nextRow,
    fieldset(
      "Font",
      row(labelled("Font", family), labelled("Font size", size)),
      row(labelled("Bold", bold), labelled("Italic", italic))
    ),
    alignment,
    error,
    dialogActions(ok, cancel)
  );
  let choices = [
    ...Object.values(stylesOf(model, "paragraph")).map((style) => {
      let linked = model.paragraphStyles?.styles[style.id]?.linkedStyle ?? model.characterStyles?.styles[style.id]?.linkedStyle;
      return { kind: kindOf(linked ? "linked" : "paragraph"), style };
    }),
    ...["character", "table"].flatMap(
      (kind) => Object.values(stylesOf(model, kind)).map((style) => ({ kind, style }))
    )
  ].filter(({ kind }) => !tableOnly || kind === "table").filter(
    ({ style }) => isListedStyle(style) || [selection.paragraphId, selection.characterId, selection.tableId].includes(style.id)
  ).sort((a, b) => compareStylePriority(a.style, b.style));
  for (let { style, kind } of choices)
    chosen.add(new Option(localizedStyleName(style, locale), kind + ":" + style.id));
  if (modify) {
    let selected = choices.find(
      ({ kind, style }) => kind === "character" && style.id === selection.characterId
    ) ?? choices.find(({ kind, style }) => kind === "table" && style.id === selection.tableId) ?? choices.find(
      ({ kind, style }) => (kind === "paragraph" || kind === "linked") && style.id === selection.paragraphId
    );
    selected && (chosen.value = selected.kind + ":" + selected.style.id);
  }
  let toggleValue = (value) => value === void 0 ? "" : value ? "on" : "off", toggleState = (value) => value ? value === "on" : void 0, id, storedName, shownName, run = {}, paragraph = {};
  function reload() {
    let current = modify ? choices[chosen.selectedIndex] : void 0, kind = current?.kind ?? kindOf(type.value);
    type.value = kind, id = current?.style.id, storedName = current && (current.style.name ?? current.style.id), shownName = current && (builtinStyleLabel(current.style, locale) ?? storedName), shownName !== void 0 && (name.value = shownName);
    let styles = stylesOf(model, kind), bases = listedStyles(
      Object.values(styles).filter((style) => canBaseStyleOn(styles, style.id, id))
    );
    basedOn.replaceChildren(
      new Option(translate(locale, "None"), ""),
      ...bases.map((style) => new Option(localizedStyleName(style, locale), style.id))
    );
    let sourceBase = current?.style.basedOn ?? (modify ? "" : kind === "character" ? selection.characterId : kind === "table" ? selection.tableId : selection.paragraphId);
    sourceBase && modify && !bases.some((style) => style.id === sourceBase) && basedOn.add(new Option(sourceBase, sourceBase)), basedOn.value = sourceBase ?? "", basedOn.selectedIndex < 0 && (basedOn.value = "");
    let paragraphStyle = id && (kind === "paragraph" || kind === "linked") ? model.paragraphStyles?.styles[id] : void 0, tableStyle = id && kind === "table" ? model.tableStyles?.styles[id] : void 0, followingStyles = listedStyles(Object.values(stylesOf(model, "paragraph")));
    following.replaceChildren(
      new Option(translate(locale, "Same style"), ""),
      ...followingStyles.map((style) => new Option(localizedStyleName(style, locale), style.id))
    ), paragraphStyle?.next && !followingStyles.some((style) => style.id === paragraphStyle.next) && following.add(new Option(paragraphStyle.next, paragraphStyle.next)), following.value = paragraphStyle?.next ?? "", nextRow.hidden = kind === "character" || kind === "table", alignment.hidden = kind === "character", run = modify ? (kind === "table" ? tableStyle?.runFormatting : id ? model.characterStyles?.styles[id]?.formatting : void 0) ?? {} : selection.runFormatting, paragraph = modify ? (kind === "table" ? tableStyle?.paragraphFormatting : paragraphStyle?.formatting) ?? {} : selection.paragraphFormatting, family.value = run.fontFamily ?? "", size.value = run.fontSize === void 0 ? "" : String(run.fontSize), bold.value = toggleValue(run.bold), italic.value = toggleValue(run.italic), align.value = paragraph.align ?? "", align.selectedIndex < 0 && (align.value = ""), before.value = paragraph.spacingBeforeTwips === void 0 ? "" : String(paragraph.spacingBeforeTwips / 20), after.value = paragraph.spacingAfterTwips === void 0 ? "" : String(paragraph.spacingAfterTwips / 20);
  }
  let close = () => {
    setDialogOpen(dialog, false), dialog.remove();
  };
  return chosen.addEventListener("change", reload), type.addEventListener("change", reload), cancel.addEventListener("click", close), onDialogDismiss(dialog, close), ok.addEventListener("click", () => {
    if (!name.value.trim() || !size.checkValidity() || !alignment.hidden && (!before.checkValidity() || !after.checkValidity())) {
      error.hidden = false;
      return;
    }
    let runFormatting = { ...run }, changeFamily = family.value.trim();
    if (changeFamily !== (run.fontFamily ?? "") && (changeFamily ? runFormatting.fontFamily = changeFamily : delete runFormatting.fontFamily, runFormatting.fontTheme)) {
      let { ascii: _ascii, hAnsi: _hAnsi, ...otherScripts } = runFormatting.fontTheme;
      Object.keys(otherScripts).length ? runFormatting.fontTheme = otherScripts : delete runFormatting.fontTheme;
    }
    let changeSize = size.value ? size.valueAsNumber : void 0;
    changeSize === void 0 ? delete runFormatting.fontSize : runFormatting.fontSize = changeSize;
    for (let [key, value] of [
      ["bold", toggleState(bold.value)],
      ["italic", toggleState(italic.value)]
    ])
      value === void 0 ? delete runFormatting[key] : runFormatting[key] = value;
    let paragraphFormatting = { ...paragraph }, textAlign = ALIGNMENTS.find(([value]) => align.value === value)?.[0];
    textAlign !== (paragraph.align ?? "") && (delete paragraphFormatting.justification, textAlign ? paragraphFormatting.align = textAlign : delete paragraphFormatting.align);
    for (let [key, input] of [
      ["spacingBeforeTwips", before],
      ["spacingAfterTwips", after]
    ])
      input.value ? paragraphFormatting[key] = twipsFromPoints(input.valueAsNumber) : delete paragraphFormatting[key];
    let kind = kindOf(type.value), common = {
      ...id !== void 0 && { id },
      name: storedName !== void 0 && name.value === shownName ? storedName : name.value,
      ...basedOn.value && { basedOn: basedOn.value },
      runFormatting
    }, edit = kind === "character" ? { ...common, kind } : kind === "table" ? { ...common, kind, paragraphFormatting } : {
      ...common,
      kind,
      paragraphFormatting,
      ...following.value && { next: following.value }
    };
    submit(edit) ? close() : error.hidden = false;
  }), reload(), localizeDialog(dialog, locale), {
    element: dialog,
    open: () => {
      setDialogOpen(dialog, true), name.focus();
    }
  };
}

export { alignTableCells, applyCharacterStyle, characterStyleAtSelection, commitStyleEdit, createStyleDialog, currentTable, localizedStyleName, patchTableNode, reorderTableRows, replaceTableWithText, selectTableParts, selectionStyle, splitWithFollowingStyle, syncCharacterStylePicker, tableCellSelectionPlugin };
