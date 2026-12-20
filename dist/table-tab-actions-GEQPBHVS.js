import { selectTableParts, alignTableCells, currentTable, patchTableNode, createStyleDialog, selectionStyle, reorderTableRows, replaceTableWithText } from './chunk-NZ76TWNO.js';
import { DEFAULT_PEN, setCellBorders, tableBorderContext, applyCellFill, paintCellBorder } from './chunk-BO7GNTYD.js';
import { restructureWith, paragraphIdFactory } from './chunk-GQ6ZFMWB.js';
import './chunk-JNQGRNCT.js';
import './chunk-SJPO6FLV.js';
import { runToInlineNodes } from './chunk-FU4VYB3J.js';
import './chunk-KDY46UHK.js';
import { focusView } from './chunk-PZBPXGA7.js';
import { freeformTableReason, tableTabContext, tableTabReason, tableCells } from './chunk-MEMDL3FU.js';
import './chunk-XHJJUU4V.js';
import './chunk-JSYSA4ZH.js';
import './chunk-3LT6TJYK.js';
import './chunk-ZZUX2FBI.js';
import './chunk-WOFLDOT6.js';
import './chunk-SQRRQOZ2.js';
import './chunk-2AZB2GWX.js';
import './chunk-ANRZNAGD.js';
import './chunk-CBKCDKX5.js';
import './chunk-IGOO5A6Z.js';
import './chunk-LACM3QU7.js';
import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import './chunk-SSC5GBMW.js';
import './chunk-XKXWONYI.js';
import './chunk-RGEZWTHL.js';
import './chunk-QGWYIPRI.js';
import './chunk-6IHET2RT.js';
import { createDialogShell, dialogActions, onDialogDismiss, localizeDialog, setDialogOpen } from './chunk-3KBFP3ZH.js';
import './chunk-QXQX7BJN.js';
import { numberInput, selectOf, labelled, textInput, dialogButton } from './chunk-YWXTCBDD.js';
import './chunk-PRM37JPW.js';
import './chunk-MYBHPSZO.js';
import { openColorGridPopover } from './chunk-BIMWSURU.js';
import { mountPopover, closeRibbonPopover } from './chunk-YT74G3VA.js';
import './chunk-AIVGOBMC.js';
import './chunk-KGFONXPF.js';
import { translate } from './chunk-Z7YCQDRB.js';
import './chunk-H5AT22L4.js';
import './chunk-XDXV6CB6.js';
import './chunk-NAKEBNZ7.js';
import './chunk-4KOXU7WR.js';
import './chunk-T6EMGSYR.js';
import './chunk-IQYJ42MR.js';
import './chunk-47WTSTKU.js';
import './chunk-H3QEETLK.js';
import './chunk-TZ2VVY2T.js';
import './chunk-SYGHA7SR.js';
import './chunk-2TCULM42.js';
import './chunk-CKDVQ2AH.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-3XKF7JBA.js';
import './chunk-MZGVOHL4.js';
import './chunk-QHBIZZ3I.js';
import './chunk-7X42NJZ3.js';
import './chunk-4INH5I6K.js';
import './chunk-XGNGEFUC.js';
import './chunk-DHWAV7LQ.js';
import './chunk-MWREP5AP.js';
import './chunk-HN33O5PV.js';
import './chunk-TTNA77S6.js';
import './chunk-WC5W64BE.js';
import './chunk-CTSB7KYE.js';
import './chunk-MAEH2HZS.js';
import './chunk-UBTDBINW.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-442Y4HNT.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { setTableLook, resolveCellVisuals, styleCatalogsOf, editStyleCatalogs } from 'ooxml-core/docx';
import { DEFAULT_TABLE_LOOK, cssBorderSide } from 'ooxml-core/docx/ui';
import { twipsFromPixels } from 'ooxml-core/units';

// src/docx/table-draw.ts
var drawing = /* @__PURE__ */ new WeakMap();
function toggleTableDraw(core, mode, pen) {
  let canvas = core.shell.canvas, view = core.view;
  if (!canvas || !view) return;
  let active = canvas.dataset.tableDraw === mode;
  if (drawing.get(canvas)?.abort(), delete canvas.dataset.tableDraw, active) {
    core.refreshControls();
    return;
  }
  let controller = new AbortController();
  drawing.set(canvas, controller), canvas.dataset.tableDraw = mode;
  let { signal } = controller, finish = () => {
    controller.abort(), delete canvas.dataset.tableDraw, drawing.delete(canvas), core.refreshControls();
  };
  if (mode !== "paint") {
    import('./table-freeform-ZOOFZ37C.js').then(({ startFreeformTable }) => {
      signal.aborted || startFreeformTable(core, canvas, mode, signal);
    }).catch((error) => core.host.reportError(error)), listenForEscape(canvas, signal, finish), core.refreshControls();
    return;
  }
  let start = null, cellOf = (event) => event.target instanceof Element ? event.target.closest("td, .dve-print-cell") : null;
  canvas.addEventListener(
    "pointerdown",
    (event) => {
      if (event.button !== 0) return;
      let cell = cellOf(event);
      if (!cell || tableTabReason(core, "draw", tableTabContext(view.state))) return finish();
      start = cell, event.preventDefault(), event.stopImmediatePropagation();
    },
    { capture: true, signal }
  ), canvas.addEventListener(
    "pointercancel",
    () => {
      start = null;
    },
    { signal }
  ), canvas.addEventListener(
    "pointerup",
    (event) => {
      let anchor = start;
      start = null;
      let cell = cellOf(event), context = tableTabContext(view.state);
      if (!anchor || cell !== anchor || !context || tableTabReason(core, "draw", context)) return;
      let cells = tableCells(context.node, context.pos), target = cell instanceof HTMLTableCellElement ? cells.find(({ pos }) => view.nodeDOM(pos) === cell) : cells.find(
        ({ node }) => cell instanceof HTMLElement && node.firstChild?.attrs.id === cell.dataset.tableCellParagraph
      );
      if (!target) return;
      event.preventDefault(), event.stopImmediatePropagation();
      let rect = cell.getBoundingClientRect(), nearest = [
        ["top", Math.abs(rect.top - event.clientY)],
        ["bottom", Math.abs(rect.bottom - event.clientY)],
        ["left", Math.abs(rect.left - event.clientX)],
        ["right", Math.abs(rect.right - event.clientX)]
      ];
      nearest.sort((a, b) => a[1] - b[1]);
      let side = nearest[0]?.[0];
      side && paintCellBorder(view, context.pos, target.row, target.column, side, pen);
    },
    { capture: true, signal }
  ), listenForEscape(canvas, signal, finish), core.refreshControls();
}
function listenForEscape(canvas, signal, finish) {
  canvas.getRootNode().addEventListener(
    "keydown",
    (event) => {
      !(event instanceof KeyboardEvent) || event.key !== "Escape" || (event.preventDefault(), finish());
    },
    { capture: true, signal }
  );
}
function stylePreview(style, look, catalog, theme) {
  let table = document.createElement("span");
  table.className = "dve-table-style-preview", table.setAttribute("aria-hidden", "true");
  let model = {
    type: "table",
    id: "",
    rows: [],
    style: style.id,
    look: look ?? DEFAULT_TABLE_LOOK
  };
  for (let row = 0; row < 3; row++)
    for (let column = 0; column < 3; column++) {
      let cell = document.createElement("span"), visuals = resolveCellVisuals(
        model,
        { paragraphs: [] },
        {
          row,
          lastRow: row,
          rowCount: 3,
          column,
          lastColumn: column,
          columnCount: 3
        },
        catalog,
        theme
      );
      visuals.shadingFill && (cell.style.backgroundColor = visuals.shadingFill);
      for (let side of ["top", "bottom", "left", "right"])
        cell.style.setProperty(`border-${side}`, cssBorderSide(visuals.borders?.[side]) ?? "none");
      cell.textContent = column === 0 ? "Aa" : "\u2022", table.append(cell);
    }
  return table;
}
function adjacentGalleryRow(options, current, direction) {
  let origin = current.getBoundingClientRect();
  return options.flatMap((option, index) => {
    let box = option.getBoundingClientRect(), row = direction * (box.top - origin.top);
    return row > 1 ? [{ index, row, sideways: Math.abs(box.left - origin.left) }] : [];
  }).sort((a, b) => a.row - b.row || a.sideways - b.sideways)[0]?.index ?? options.indexOf(current);
}
function styleFamily(id) {
  return id === "LightList" || id.startsWith("ListTable") ? "List Tables" : id === "LightGrid" || id === "TableGrid" || id.startsWith("GridTable") ? "Grid Tables" : "Plain Tables";
}
function openTableStyles(core, view, context, table, { installTableStylePreset, TABLE_STYLE_PRESETS }) {
  let anchor = core.shell.toolbar?.querySelector(
    '[data-table-command="styles"]'
  );
  if (!anchor) return;
  let pop = document.createElement("div");
  pop.className = "ribbon-popover dve-table-style-gallery", pop.setAttribute("role", "group"), pop.setAttribute("aria-label", translate(core.locale, "Table Styles"));
  let list = document.createElement("div");
  list.className = "dve-table-style-list", list.setAttribute("role", "listbox"), list.setAttribute("aria-label", translate(core.locale, "Table Styles")), pop.append(list);
  let options = [], focusOption = (index) => {
    let next = options[index];
    if (next) {
      for (let option of options) option.tabIndex = option === next ? 0 : -1;
      next.focus();
    }
  };
  list.addEventListener("keydown", (event) => {
    if (!(event.target instanceof HTMLButtonElement)) return;
    let index = options.indexOf(event.target);
    if (index < 0) return;
    let next;
    switch (event.key) {
      case "Home":
        next = 0;
        break;
      case "End":
        next = options.length - 1;
        break;
      case "ArrowLeft":
        next = index - 1;
        break;
      case "ArrowRight":
        next = index + 1;
        break;
      case "ArrowUp":
      case "ArrowDown":
        next = adjacentGalleryRow(options, event.target, event.key === "ArrowUp" ? -1 : 1);
        break;
      default:
        return;
    }
    event.preventDefault(), event.stopPropagation(), focusOption(Math.max(0, Math.min(options.length - 1, next)));
  });
  let catalog = core.model.tableStyles, documentStyles = Object.values(catalog?.styles ?? {}), contextNow = () => {
    if (core.view !== view || core.targetView() !== view) return;
    let active = tableTabContext(view.state);
    if (active?.node.attrs.id === context.node.attrs.id && !tableTabReason(core, "styles", active))
      return active;
  }, apply = (style) => {
    let active = contextNow(), current = active && currentTable(core.model, active);
    if (!current || !active) return;
    let catalogs = styleCatalogsOf(core.model), styles = style ? installTableStylePreset(catalogs.tableStyles, style) : catalogs.tableStyles, tr = view.state.tr;
    styles !== catalogs.tableStyles && tr.setDocAttribute("styleCatalogs", { ...catalogs, tableStyles: styles });
    let { style: _old, borders, ...next } = current, keepBorders = borders && (!style || current.style || !active.node.attrs.starterGrid);
    patchTableNode(
      tr,
      active.pos,
      active.node,
      {
        ...next,
        ...keepBorders && { borders },
        ...style && { style: style.id, look: current.look ?? DEFAULT_TABLE_LOOK }
      },
      styles,
      core.model.theme
    ), style && active.node.attrs.starterGrid && tr.setNodeAttribute(active.pos, "starterGrid", false), dispatchTableEdit(view, tr);
  }, add = (label, action, tile) => {
    let button = document.createElement("button");
    return button.type = "button", tile && (button.setAttribute("role", "option"), button.setAttribute("aria-selected", String(tile.selected)), button.tabIndex = -1, options.push(button)), tile && button.append(tile.preview), button.append(label), button.addEventListener("mousedown", (event) => event.preventDefault()), button.addEventListener("click", () => {
      closeRibbonPopover(), anchor.focus(), action();
    }), (tile?.group ?? pop).append(button), button;
  }, addFamily = (label, styles) => {
    if (!styles.length) return;
    let group = document.createElement("div");
    group.className = "dve-table-style-family", group.setAttribute("role", "group"), group.setAttribute("aria-label", translate(core.locale, label));
    let heading = document.createElement("div");
    heading.className = "dve-table-style-heading", heading.textContent = translate(core.locale, label), heading.setAttribute("aria-hidden", "true"), group.append(heading);
    for (let preset of styles) {
      let own = catalog?.styles[preset.id], style = own ?? preset;
      add(
        own?.name ?? translate(core.locale, preset.name ?? preset.id),
        () => apply(style),
        {
          group,
          selected: table.style === style.id,
          preview: stylePreview(
            style,
            table.look,
            installTableStylePreset(catalog, style),
            core.model.theme
          )
        }
      );
    }
    list.append(group);
  };
  for (let family of ["Plain Tables", "Grid Tables", "List Tables"])
    addFamily(
      family,
      TABLE_STYLE_PRESETS.filter(({ id }) => styleFamily(id) === family)
    );
  let builtins = new Set(TABLE_STYLE_PRESETS.map(({ id }) => id));
  addFamily(
    "Custom Tables",
    documentStyles.filter(({ id }) => !builtins.has(id))
  );
  let edit = (modify2) => {
    if (!contextNow()) return;
    let dialog = createStyleDialog({
      model: core.model,
      selection: selectionStyle(view, core.model),
      locale: core.locale,
      modify: modify2,
      tableOnly: true,
      submit: (edit2) => {
        let now = contextNow(), current = now && currentTable(core.model, now);
        if (!now || !current || edit2.kind !== "table") return false;
        let result = editStyleCatalogs(styleCatalogsOf(core.model), edit2);
        if (!result) return false;
        let tr = view.state.tr.setDocAttribute("styleCatalogs", result.catalogs);
        if (!modify2)
          patchTableNode(
            tr,
            now.pos,
            now.node,
            { ...current, style: result.id },
            result.catalogs.tableStyles,
            core.model.theme
          );
        else {
          let models = new Map(
            core.model.blocks.flatMap(
              (block) => block.type === "table" ? [[block.id, block]] : []
            )
          );
          view.state.doc.forEach((node, pos) => {
            if (node.type.name !== "table" || node.attrs.structureEditable === false) return;
            let model = models.get(String(node.attrs.id));
            model && patchTableNode(tr, pos, node, model, result.catalogs.tableStyles, core.model.theme);
          });
        }
        return dispatchTableEdit(view, tr), true;
      }
    }), root = anchor.getRootNode();
    root instanceof ShadowRoot ? root.append(dialog.element) : core.element.append(dialog.element), dialog.open();
  };
  add(translate(core.locale, "New Table Style"), () => edit(false));
  let modify = add(translate(core.locale, "Modify Table Style"), () => edit(true));
  modify.disabled = !documentStyles.length, modify.disabled && (modify.title = translate(core.locale, "tableTab.noStyle")), add(translate(core.locale, "Clear Table Style"), () => apply()), mountPopover(anchor, pop, anchor) && focusOption(
    Math.max(
      0,
      options.findIndex((option) => option.getAttribute("aria-selected") === "true")
    )
  );
}

// src/docx/table-tab-dialogs.ts
function open(core, title, fields, submit, invalid = "tableTab.valueError") {
  let dialog = createDialogShell(title, "dve-format-dialog"), error = document.createElement("p");
  error.setAttribute("role", "alert"), error.hidden = true, error.textContent = translate(core.locale, invalid);
  let cancel = dialogButton("Cancel"), ok = dialogButton("OK", true);
  dialog.append(...fields, error, dialogActions(cancel, ok));
  let close = () => {
    setDialogOpen(dialog, false), dialog.remove();
  };
  cancel.addEventListener("click", close), onDialogDismiss(dialog, close), ok.addEventListener("click", () => {
    submit() ? close() : error.hidden = false;
  }), localizeDialog(dialog, core.locale);
  let root = core.shell.toolbar?.getRootNode();
  root instanceof ShadowRoot ? root.append(dialog) : core.element.append(dialog), setDialogOpen(dialog, true);
}
function openTableFormula(core, above, submit) {
  let input = textInput();
  input.maxLength = 128, input.value = above ? "=SUM(ABOVE)" : "=SUM(LEFT)", open(
    core,
    "Formula",
    [labelled("Formula", input)],
    () => submit(input.value),
    "tableTab.formulaError"
  );
}
function openTableConvert(core, submit) {
  let select = selectOf([
    ["tabs", "Tabs"],
    ["commas", "Commas"],
    ["paragraphs", "Paragraph marks"]
  ]);
  open(
    core,
    "Convert to Text",
    [labelled("Separate text with", select)],
    () => submit(select.value === "commas" || select.value === "paragraphs" ? select.value : "tabs")
  );
}
function openTableSort(core, width, column, headerRows, submit) {
  let key = numberInput(1, width, 1);
  key.valueAsNumber = column + 1;
  let order = selectOf([
    ["ascending", "Ascending"],
    ["descending", "Descending"]
  ]), type = selectOf([
    ["text", "Text"],
    ["number", "Number"]
  ]), header = selectOf([
    ["no", "No header row"],
    ["yes", "Header Row"]
  ]);
  header.value = headerRows ? "yes" : "no", open(
    core,
    "Sort Table",
    [
      labelled("Sort Column", key),
      labelled("Sort Order", order),
      labelled("Sort Type", type),
      labelled("Sort Headers", header)
    ],
    () => key.checkValidity() && Number.isSafeInteger(key.valueAsNumber) && submit({
      column: key.valueAsNumber - 1,
      order: order.value === "descending" ? "descending" : "ascending",
      type: type.value === "number" ? "number" : "text",
      headerRows: header.value === "yes" ? Math.max(1, headerRows) : 0,
      locale: core.locale
    })
  );
}

// src/docx/table-tab-actions.ts
var pens = /* @__PURE__ */ new WeakMap();
function setPen(core, pen, action) {
  let { property, value } = action;
  if (property === "style") {
    let next = value === "grid" ? DEFAULT_PEN : value === "accent" ? { style: "double", sizeEighthPoints: 12, color: "#4472C4" } : { ...pen, style: value };
    pens.set(core, next);
  } else if (property === "sizeEighthPoints")
    pens.set(core, { ...pen, sizeEighthPoints: Number(value) });
  else {
    let { color: _old, ...base } = pen;
    pens.set(core, value === "auto" ? base : { ...base, color: value });
  }
}
function runTableTabAction(core, action, tools, opener) {
  if (action.key === "draw" && action.value !== "paint") {
    (core.shell.canvas?.dataset.tableDraw === action.value || !freeformTableReason(core)) && toggleTableDraw(core, action.value, pens.get(core) ?? DEFAULT_PEN);
    return;
  }
  let view = core.targetView(), context = view && tableTabContext(view.state);
  if (!view || !context || tableTabReason(core, action.key, context)) return;
  let { top, bottom, firstColumn, lastColumn, node, pos } = context, minimumColumn = top === bottom ? Math.min(firstColumn, lastColumn) : firstColumn === lastColumn ? firstColumn : 0, maximumColumn = top === bottom ? Math.max(firstColumn, lastColumn) : firstColumn === lastColumn ? firstColumn : (node.firstChild?.childCount ?? 1) - 1, pen = pens.get(core) ?? DEFAULT_PEN;
  if (action.key === "gridlines") {
    core.shell.canvas?.toggleAttribute("data-table-gridlines"), core.refreshControls();
    return;
  }
  if (action.key === "select") {
    selectTableParts(view, context, action.value), focusView(view);
    return;
  }
  if (action.key === "margins") return core.formatDialogs.open("tableProperties", opener);
  if (action.key === "pen") return setPen(core, pen, action);
  if (action.key === "draw") return toggleTableDraw(core, action.value, pen);
  if (action.key === "borders") {
    setCellBorders(view, action.value, pen);
    return;
  }
  if (action.key === "align") return alignTableCells(view, context, action);
  if (!context.plain && (action.key === "distributeRows" || action.key === "distributeColumns")) {
    distributeMerged(core, view, action.key, tools);
    return;
  }
  let table = currentTable(core.model, context);
  if (!table) return;
  let selection = view.state.selection, valid = () => core.targetView() === view && view.state.selection.eq(selection) && !tableTabReason(core, action.key, tableTabContext(view.state)), apply = (updated) => {
    let tr = patchTableNode(
      view.state.tr,
      pos,
      node,
      updated,
      core.model.tableStyles,
      core.model.theme
    );
    dispatchTableEdit(view, tr);
  };
  switch (action.key) {
    case "styles":
      openTableStyles(core, view, context, table, tools);
      break;
    case "shading": {
      let anchor = core.shell.toolbar?.querySelector(
        '[data-table-command="shading"]'
      );
      if (!anchor) break;
      openColorGridPopover(
        anchor,
        (value, theme) => {
          let current = tableBorderContext(view.state);
          if (!current || !valid()) return;
          let tr = view.state.tr;
          applyCellFill(tr, current, "cell", value === "none" ? null : value, theme), dispatchTableEdit(view, tr);
        },
        { noneLabel: "No color", theme: core.model.theme }
      );
      break;
    }
    case "look": {
      let look = table.look ?? DEFAULT_TABLE_LOOK;
      apply(setTableLook(table, { ...look, [action.flag]: !look[action.flag] }));
      break;
    }
    case "autoFit":
      apply(tools.autoFitTable(table, action.value));
      break;
    case "repeat":
      apply(tools.repeatTableRows(table, top, bottom));
      break;
    case "size":
    case "distributeColumns":
    case "distributeRows": {
      let width = twipsFromPixels(core.contentWidth()), value = action.key === "size" ? Math.round(action.value * 1440) : void 0;
      if (action.key === "distributeColumns" || action.key === "size" && action.dimension === "width")
        apply(tools.resizeTableColumns(table, minimumColumn, maximumColumn, width, value));
      else {
        let tableDOM = view.nodeDOM(pos), rows = tableDOM instanceof HTMLTableElement ? tableDOM.rows : null, measured = table.rows.map(
          (_, index) => table.rowProperties?.[index]?.heightTwips ?? Math.max(1, Math.round((rows?.[index]?.offsetHeight || 20) * 15))
        );
        apply(tools.resizeTableRows(table, top, bottom, measured, value));
      }
      break;
    }
    case "formula":
      openTableFormula(core, top > 0 || firstColumn === 0, (instruction) => {
        if (!valid()) return false;
        let active = currentTable(core.model, context), runs = active && tools.tableFormulaRuns(active, top, firstColumn, instruction);
        if (!runs) return false;
        let nodes = runs.flatMap((run) => runToInlineNodes(run)), { from, to } = view.state.selection;
        return dispatchTableEdit(view, view.state.tr.replaceWith(from, to, nodes).scrollIntoView()), true;
      });
      break;
    case "convert":
      openTableConvert(core, (separator) => valid() ? (replaceTableWithText(view, context, tools.tableToText(table, separator)), true) : false);
      break;
    case "sort": {
      let width = node.firstChild?.childCount ?? 0, count = table.rowProperties?.findIndex((row) => !row.header) ?? 0;
      openTableSort(core, width, firstColumn, count < 0 ? table.rows.length : count, (settings) => valid() ? (reorderTableRows(view, context, table, tools.sortTableRows(table, settings)), true) : false);
      break;
    }
  }
}
function distributeMerged(core, view, key, tools) {
  let pos = tableTabContext(view.state)?.pos;
  restructureWith(
    view,
    ({ skeleton, rect, selected }) => {
      let whole = selected.length === 1;
      if (key === "distributeColumns") {
        let last2 = (skeleton.grid?.length ?? 1) - 1, uneven = skeleton.rows.some(
          (cells, row) => cells.some((cell) => (cell.gridSpan ?? 1) > 1) || cells.length !== skeleton.grid?.length || skeleton.rowProperties?.[row]?.gridBefore
        ), range = whole ? { firstRow: 0, lastRow: skeleton.rows.length - 1, firstCol: 0, lastCol: last2 } : rect, evened = uneven ? tools.distributeRowCells(skeleton, range) : void 0;
        return evened || tools.resizeTableColumns(
          skeleton,
          whole ? 0 : rect.firstCol,
          whole ? last2 : rect.lastCol,
          twipsFromPixels(core.contentWidth())
        );
      }
      let tableDOM = pos === void 0 ? null : view.nodeDOM(pos), rows = tableDOM instanceof HTMLTableElement ? tableDOM.rows : null, measured = skeleton.rows.map(
        (_, index) => skeleton.rowProperties?.[index]?.heightTwips ?? Math.max(1, Math.round((rows?.[index]?.offsetHeight || 20) * 15))
      ), last = skeleton.rows.length - 1;
      return tools.resizeTableRows(
        skeleton,
        whole ? 0 : rect.firstRow,
        whole ? last : rect.lastRow,
        measured
      );
    },
    paragraphIdFactory(view)
  );
}

export { runTableTabAction };
