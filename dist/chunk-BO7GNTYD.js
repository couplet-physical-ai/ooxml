import { dispatchTableEdit } from './chunk-OWNZK2S2.js';
import { borderThemeReference, borderThemeFields } from 'ooxml-core/docx/ui';

// src/docx/table-shading.ts
function readCellFill(ctx, state, scope) {
  let fills = /* @__PURE__ */ new Set();
  return state.doc.nodeAt(ctx.tablePos)?.forEach(
    (row, _offset, rowIndex) => row.forEach((cell, _cellOffset, column) => {
      if (scope === "cell" && (rowIndex < ctx.rect.top || rowIndex > ctx.rect.bottom || column < ctx.rect.left || column > ctx.rect.right))
        return;
      let fill = cell.attrs.shadingFill;
      fills.add(
        typeof fill == "string" && /^#[0-9a-f]{6}$/i.test(fill) ? fill.toLowerCase() : null
      );
    })
  ), fills.size === 1 ? [...fills][0] : void 0;
}
function applyCellFill(tr, ctx, scope, fill, theme) {
  let table = tr.doc.nodeAt(ctx.tablePos);
  table && table.forEach(
    (row, rowOffset, rowIndex) => row.forEach((cell, cellOffset, column) => {
      scope === "cell" && (rowIndex < ctx.rect.top || rowIndex > ctx.rect.bottom || column < ctx.rect.left || column > ctx.rect.right) || tr.setNodeMarkup(ctx.tablePos + 2 + rowOffset + cellOffset, void 0, {
        ...cell.attrs,
        shadingFill: fill,
        directShadingFill: fill ?? "auto",
        directShadingThemeFill: fill && theme ? theme : null,
        shadingEdited: true
      });
    })
  );
}
var DEFAULT_PEN = { style: "single", sizeEighthPoints: 4 }, OPPOSITE = {
  top: "bottom",
  bottom: "top",
  left: "right",
  right: "left"
}, parse = (value) => {
  if (typeof value != "string") return {};
  try {
    let parsed = JSON.parse(value);
    return parsed && typeof parsed == "object" ? parsed : {};
  } catch {
    return {};
  }
}, visible = (side) => !!(side && side.style && side.style !== "none" && side.style !== "nil");
function tableBorderContext(state) {
  let { $from, ranges } = state.selection;
  for (let depth = $from.depth; depth > 0; depth--) {
    let table = $from.node(depth);
    if (table.type.name !== "table") continue;
    if (table.attrs.structureEditable === false) return null;
    let tablePos = $from.before(depth), cells = [];
    return table.forEach((row, rowOffset, rowIndex) => {
      row.forEach((cell, cellOffset, column) => {
        let pos = tablePos + 1 + rowOffset + 1 + cellOffset;
        ranges.some(
          ({ $from: $from2, $to }) => Math.max($from2.pos, pos + 1) <= Math.min($to.pos, pos + cell.nodeSize - 1)
        ) && cells.push({ pos, row: rowIndex, column, node: cell });
      });
    }), cells.length ? {
      tablePos,
      rows: table.childCount,
      columns: table.firstChild?.childCount ?? 0,
      rect: {
        top: Math.min(...cells.map((cell) => cell.row)),
        bottom: Math.max(...cells.map((cell) => cell.row)),
        left: Math.min(...cells.map((cell) => cell.column)),
        right: Math.max(...cells.map((cell) => cell.column))
      },
      cells
    } : null;
  }
  return null;
}
function edgesOf(preset, rect) {
  let edges = [];
  for (let row = rect.top; row <= rect.bottom; row++)
    for (let column = rect.left; column <= rect.right; column++) {
      let outside = {
        top: row === rect.top,
        bottom: row === rect.bottom,
        left: column === rect.left,
        right: column === rect.right
      };
      for (let side of ["top", "bottom", "left", "right"]) {
        let isOutside = outside[side], horizontal = side === "top" || side === "bottom";
        (preset === "all" || preset === "outside" && isOutside || preset === "insideH" && horizontal && !isOutside || preset === "insideV" && !horizontal && !isOutside || preset === side && isOutside) && edges.push({ row, column, side });
      }
    }
  return edges;
}
var current = (ctx, state, row, column) => {
  let cell = state.doc.nodeAt(ctx.tablePos)?.child(row).child(column);
  return parse(cell?.attrs.borders);
};
function applyEdits(view, ctx, edits, shading) {
  let all = /* @__PURE__ */ new Map(), add = (edit) => all.set(`${edit.row}:${edit.column}:${edit.side}`, edit);
  for (let edit of edits) {
    add(edit);
    let shared = {
      row: edit.row + (edit.side === "bottom" ? 1 : edit.side === "top" ? -1 : 0),
      column: edit.column + (edit.side === "right" ? 1 : edit.side === "left" ? -1 : 0)
    };
    shared.row >= 0 && shared.row < ctx.rows && shared.column >= 0 && shared.column < ctx.columns && add({ ...shared, side: OPPOSITE[edit.side], pen: edit.pen });
  }
  let tr = view.state.tr, table = view.state.doc.nodeAt(ctx.tablePos);
  if (!table) return false;
  let grouped = /* @__PURE__ */ new Map();
  for (let edit of all.values())
    grouped.set(`${edit.row}:${edit.column}`, [
      ...grouped.get(`${edit.row}:${edit.column}`) ?? [],
      edit
    ]);
  let rowOffset = ctx.tablePos + 1;
  return table.forEach((row, _offset, rowIndex) => {
    let cellPos = rowOffset + 1;
    row.forEach((cell, _cellOffset, column) => {
      let group = grouped.get(`${rowIndex}:${column}`);
      if (group) {
        let visual = parse(cell.attrs.borders), direct = parse(cell.attrs.directBorders);
        for (let edit of group) {
          let previous = direct[edit.side] ?? visual[edit.side], stored = edit.pen ? {
            style: edit.pen.style,
            sizeEighthPoints: edit.pen.sizeEighthPoints,
            ...previous?.shadow !== void 0 ? { shadow: previous.shadow } : {},
            ...previous?.spacePoints !== void 0 ? { spacePoints: previous.spacePoints } : {},
            ...edit.pen.color ? { color: edit.pen.color, ...borderThemeFields(edit.pen.theme) } : {}
          } : { style: "none", sizeEighthPoints: 4 };
          visual[edit.side] = stored, direct[edit.side] = stored;
        }
        tr.setNodeMarkup(cellPos, void 0, {
          ...cell.attrs,
          borders: JSON.stringify(visual),
          directBorders: JSON.stringify(direct)
        });
      }
      cellPos += cell.nodeSize;
    }), rowOffset += row.nodeSize;
  }), shading && applyCellFill(tr, ctx, shading.scope, shading.fill, shading.theme), tr.docChanged ? (dispatchTableEdit(view, tr), true) : false;
}
function setCellBorders(view, preset, pen = DEFAULT_PEN) {
  let ctx = tableBorderContext(view.state);
  if (!view.editable || !ctx) return false;
  let edges = edgesOf(preset === "none" ? "all" : preset, ctx.rect);
  if (!edges.length) return false;
  let allHave = preset !== "none" && edges.every((edge) => visible(current(ctx, view.state, edge.row, edge.column)[edge.side]));
  return applyEdits(
    view,
    ctx,
    edges.map((edge) => ({ ...edge, pen: preset === "none" || allHave ? null : pen }))
  );
}
function paintCellBorder(view, tablePos, row, column, side, pen) {
  let table = view.state.doc.nodeAt(tablePos);
  if (!view.editable || table?.type.name !== "table" || table.attrs.structureEditable === false || !table.maybeChild(row)?.maybeChild(column))
    return false;
  let ctx = {
    tablePos,
    rows: table.childCount,
    columns: table.firstChild?.childCount ?? 0,
    rect: { top: row, bottom: row, left: column, right: column }};
  return applyEdits(view, ctx, [{ row, column, side, pen }]);
}
var wholeTable = (ctx) => ({
  top: 0,
  bottom: ctx.rows - 1,
  left: 0,
  right: ctx.columns - 1
});
function applyCellBorderSettings(view, settings) {
  let ctx = tableBorderContext(view.state);
  if (!view.editable || !ctx) return false;
  let rect = settings.scope === "table" ? wholeTable(ctx) : ctx.rect, edits = [];
  for (let [key, preset] of [
    ["top", "top"],
    ["bottom", "bottom"],
    ["left", "left"],
    ["right", "right"],
    ["insideH", "insideH"],
    ["insideV", "insideV"]
  ])
    for (let edge of edgesOf(preset, rect))
      edits.push({ ...edge, pen: settings.sides[key] ? settings.pen : null });
  return applyEdits(
    view,
    ctx,
    edits,
    settings.fill === void 0 ? void 0 : {
      scope: settings.scope,
      fill: settings.fill,
      ...settings.fillTheme ? { theme: settings.fillTheme } : {}
    }
  );
}
function readCellBorderSettings(state, scope) {
  let ctx = tableBorderContext(state);
  if (!ctx) return null;
  let rect = scope === "table" ? wholeTable(ctx) : ctx.rect, sides = {}, pen;
  for (let key of ["top", "bottom", "left", "right", "insideH", "insideV"]) {
    let edges = edgesOf(key, rect);
    sides[key] = edges.length > 0 && edges.every((edge) => {
      let side = current(ctx, state, edge.row, edge.column)[edge.side];
      return visible(side) && !pen && (pen = {
        style: side?.style ?? "single",
        sizeEighthPoints: side?.sizeEighthPoints ?? 4,
        ...side?.color ? { color: side.color } : {},
        ...side?.color && side.themeColor ? { theme: borderThemeReference(side) } : {}
      }), visible(side);
    });
  }
  return { scope, sides, pen: pen ?? DEFAULT_PEN };
}

export { DEFAULT_PEN, applyCellBorderSettings, applyCellFill, paintCellBorder, readCellBorderSettings, readCellFill, setCellBorders, tableBorderContext };
