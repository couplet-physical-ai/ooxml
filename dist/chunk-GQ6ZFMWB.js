import { skeletonOf, slotsOf, nodeFromResult } from './chunk-KDY46UHK.js';
import { dispatchTableEdit, tableCaret } from './chunk-OWNZK2S2.js';
import { schema } from './chunk-QGWYIPRI.js';
import { tableGrid, RESTRUCTURE_TABLE_META, expectDefined, rowSpanOf, insertCellsShiftRight, deleteCellsShiftLeft, insertCellsShiftDown, deleteCellsShiftUp, closeRect, mergeCells, deleteColumns, insertColumn, deleteRow, insertRow, splitCell } from 'ooxml-core/docx/ui';
import { TextSelection, Selection } from 'prosemirror-state';
import { Fragment } from 'prosemirror-model';

function cellCaret(tr, table, tablePos, cell) {
  let pos = tablePos + 2;
  table.forEach(
    (row, rowOffset) => row.forEach((node, offset) => {
      node === cell && (pos = tablePos + rowOffset + offset + 2);
    })
  );
  let textStart;
  return cell?.forEach((block, offset) => {
    block.isTextblock && (textStart ??= pos + offset + 2);
  }), textStart === void 0 ? Selection.near(tr.doc.resolve(pos + 1), 1) : TextSelection.create(tr.doc, textStart);
}
function selectionAfterRestructure(tr, ctx, action, table, outcome, caret) {
  let { tablePos, rect } = ctx;
  if (action === "rowBefore" || action === "rowAfter" || action === "columnBefore" || action === "columnAfter")
    return tableCaret(tr, table, tablePos, caret);
  let slots = slotsOf(table), cellAt = (row, column) => slots[row]?.find((slot) => slot.col <= column && column < slot.col + slot.span)?.cell;
  if (action === "deleteRow" && rect.firstRow >= table.childCount)
    return Selection.near(tr.doc.resolve(tablePos + table.nodeSize), 1);
  if (action === "deleteRow" || action === "deleteColumn") {
    let cell = action === "deleteRow" ? cellAt(rect.firstRow, 0) : cellAt(0, Math.min(rect.firstCol, (outcome.grid?.length ?? 1) - 1));
    return cellCaret(tr, table, tablePos, cell);
  }
  if (action === "splitCell" || action === "deleteCellsUp" || action === "insertCellsDown" || action === "deleteCellsLeft" || action === "insertCellsRight")
    return cellCaret(tr, table, tablePos, cellAt(rect.firstRow, rect.firstCol));
  let closed = closeRect(ctx.skeleton, ctx.mergeRect);
  return cellCaret(tr, table, tablePos, closed && cellAt(closed.firstRow, closed.firstCol));
}
function splitSelection(selection, size, newId) {
  let { skeleton, cells } = selection, only = cells.length === 1 ? cells[0] : void 0;
  if (only) return splitCell(skeleton, only.row, only.index, size.rows, size.columns, newId, size);
  if (cells.length < 2) return;
  if (size.merge !== false) {
    let closed = closeRect(skeleton, selection.mergeRect), merged = closed && mergeCells(skeleton, closed, newId), grid = merged && tableGrid(merged), origin = closed && grid?.cellAt(closed.firstRow, closed.firstCol);
    return !merged || !closed || !origin ? void 0 : splitCell(merged, closed.firstRow, origin.index, size.rows, size.columns, newId);
  }
  let table = skeleton, order = [...cells].sort((a, b) => b.row - a.row || b.index - a.index);
  for (let cell of order)
    if (table = table && splitCell(table, cell.row, cell.index, size.rows, size.columns, newId), !table) return;
  return table;
}
function splitDimensions(selection) {
  let grid = tableGrid(selection.skeleton);
  if (!grid) return;
  if (selection.cells.length > 1) {
    let { firstRow, lastRow, firstCol, lastCol } = selection.mergeRect;
    return { rows: lastRow - firstRow + 1, columns: lastCol - firstCol + 1, merge: true };
  }
  let only = selection.cells[0], entry = only && grid.rows[only.row]?.[only.index];
  if (!entry) return;
  let rows = rowSpanOf(grid, entry);
  return { rows, columns: entry.span > 1 || rows > 1 ? entry.span : 2 };
}

// src/docx/table-restructure-commands.ts
var GRID_COMMANDS = /* @__PURE__ */ new Set([
  "rowBefore",
  "rowAfter",
  "columnBefore",
  "columnAfter",
  "mergeCells",
  "splitCell",
  "deleteCellsUp",
  "insertCellsDown",
  "deleteCellsLeft",
  "insertCellsRight"
]), isGridCommand = (action) => GRID_COMMANDS.has(action);
function restructureContext(view, includePlain = false, selection = view.state.selection) {
  let { $from, ranges } = selection, depth = $from.depth;
  for (; depth > 0 && $from.node(depth).type !== schema.nodes.table; ) depth--;
  if (depth <= 0 || $from.depth < depth + 2) return;
  let table = $from.node(depth);
  if (!table.attrs.restructurable && (!includePlain || table.attrs.structureEditable === false))
    return;
  let last = ranges.at(-1)?.$to;
  if (!last || last.depth < depth + 2 || last.node(depth) !== table) return;
  let tablePos = $from.before(depth), skeleton = skeletonOf(table);
  if (!tableGrid(skeleton)) return;
  let slots = slotsOf(table), positions = /* @__PURE__ */ new Map();
  table.forEach(
    (row, rowOffset) => row.forEach(
      (cell, cellOffset2) => positions.set(cell, tablePos + 1 + rowOffset + 1 + cellOffset2)
    )
  );
  let selected = [];
  slots.forEach(
    (row) => row.forEach((slot, index) => {
      let pos = positions.get(slot.cell);
      slot.offset || pos === void 0 || ranges.some(({ $from: $from2, $to }) => $from2.pos < pos + slot.cell.nodeSize && $to.pos > pos) && selected.push({ slot, index });
    })
  );
  let first = selected[0], final = selected.at(-1);
  if (!first || !final) return;
  let rect = boundsOf(selected);
  return {
    table,
    tablePos,
    nested: $from.node(depth - 1).type === schema.nodes.tableCell,
    skeleton,
    selected,
    rect,
    // A drag or Shift+Arrow range defines the corners of the chosen rectangle.
    mergeRect: selection instanceof TextSelection ? boundsOf([first, final]) : rect
  };
}
function boundsOf(selected) {
  let rect = { firstRow: 1 / 0, lastRow: -1, firstCol: 1 / 0, lastCol: -1 };
  for (let { slot } of selected)
    rect.firstRow = Math.min(rect.firstRow, slot.row), rect.lastRow = Math.max(rect.lastRow, slot.row + (Number(slot.cell.attrs.rowspan) || 1) - 1), rect.firstCol = Math.min(rect.firstCol, slot.col), rect.lastCol = Math.max(rect.lastCol, slot.col + slot.span - 1);
  return rect;
}
function usesRestructure(ctx) {
  return !!(ctx && (ctx.nested || ctx.table.attrs.structureEditable === false));
}
function compute(ctx, action, newId, split) {
  let { skeleton, rect } = ctx;
  switch (action) {
    case "rowBefore":
      return insertRow(skeleton, rect.firstRow, "above", newId);
    case "rowAfter":
      return insertRow(skeleton, rect.lastRow, "below", newId);
    case "deleteRow": {
      let table = skeleton;
      for (let r = rect.lastRow; r >= rect.firstRow; r--) {
        let next = deleteRow(table, r);
        if (!next) return "table";
        table = next;
      }
      return table;
    }
    // Word measures a single selected cell from its first column, a merged one included.
    case "columnBefore":
      return insertColumn(skeleton, rect.firstCol, "left", newId);
    case "columnAfter":
      return insertColumn(
        skeleton,
        ctx.selected.length === 1 ? rect.firstCol : rect.lastCol,
        "right",
        newId
      );
    case "deleteColumn":
      return rect.firstCol === 0 && rect.lastCol >= (skeleton.grid?.length ?? 1 / 0) - 1 ? "table" : deleteColumns(skeleton, rect.firstCol, rect.lastCol);
    case "mergeCells": {
      if (ctx.selected.length < 2) return;
      let closed = closeRect(skeleton, ctx.mergeRect);
      return closed && mergeCells(skeleton, closed, newId);
    }
    case "splitCell": {
      let size = split ?? splitDimensions(splitInput(ctx));
      return size && splitSelection(splitInput(ctx), size, newId);
    }
    case "deleteCellsUp":
      return deleteCellsShiftUp(skeleton, ctx.mergeRect, newId);
    case "insertCellsDown":
      return insertCellsShiftDown(skeleton, ctx.mergeRect, newId);
    // Word leaves the rows short of the grid (gridAfter) for these two.
    case "deleteCellsLeft":
      return deleteCellsShiftLeft(skeleton, ctx.mergeRect);
    case "insertCellsRight":
      return insertCellsShiftRight(skeleton, ctx.mergeRect, newId);
  }
}
var splitInput = (ctx) => ({
  skeleton: ctx.skeleton,
  cells: ctx.selected.map(({ slot, index }) => ({ row: slot.row, index })),
  mergeRect: ctx.mergeRect
});
function canRestructure(ctx, action, split) {
  let serial = 0;
  return compute(ctx, action, () => `probe-${++serial}`, split) !== void 0;
}
function splitTarget(view) {
  let ctx = restructureContext(view, true);
  return ctx && splitDimensions(splitInput(ctx));
}
function executeRestructure(view, action, newId, split) {
  let ctx = restructureContext(view, GRID_COMMANDS.has(action));
  return !ctx || !view.editable ? false : replaceTable(view, ctx, compute(ctx, action, newId, split), newId, action);
}
function restructureWith(view, edit, newId) {
  let ctx = restructureContext(view);
  return !ctx || !view.editable ? false : replaceTable(view, ctx, edit(ctx), newId, "splitCell");
}
function cellEditTransaction(view, ctx, newId, split) {
  let action = split ? "splitCell" : "mergeCells";
  return tableTransaction(view, ctx, compute(ctx, action, newId, split), newId, action);
}
function replaceTable(view, ctx, outcome, newId, action) {
  let transaction = tableTransaction(view, ctx, outcome, newId, action);
  return transaction ? (dispatchTableEdit(view, transaction.scrollIntoView()), true) : false;
}
function tableTransaction(view, ctx, outcome, newId, action) {
  if (!outcome) return;
  let { tablePos, table } = ctx, replacement;
  if (outcome === "table" ? replacement = schema.nodes.paragraph.create({ id: newId() }) : replacement = nodeFromResult(table, outcome, ctx.nested), !replacement) return;
  let transaction = view.state.tr.replaceWith(tablePos, tablePos + table.nodeSize, replacement);
  return transaction.setMeta(RESTRUCTURE_TABLE_META, true), transaction.setSelection(
    outcome === "table" ? Selection.near(transaction.doc.resolve(tablePos + 1)) : selectionAfterRestructure(
      transaction,
      ctx,
      action,
      replacement,
      outcome,
      view.state.selection.$head
    )
  ), transaction;
}
function tableCommandUnavailableReason(action) {
  if (action === "mergeCells") return "tableTab.mergeSelection";
  if (action === "columnBefore") return "tableTab.insertColumnLeft";
}
function context(view) {
  let { $from } = view.state.selection, tableDepth = -1;
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type === schema.nodes.table) {
      tableDepth = depth;
      break;
    }
  if (tableDepth < 0 || $from.depth < tableDepth + 2) return null;
  let table = $from.node(tableDepth), width = table.childCount ? table.child(0).childCount : 0;
  if (!width || table.childCount < 1) return null;
  for (let row = 0; row < table.childCount; row++)
    if (table.child(row).childCount !== width) return null;
  return {
    table,
    tablePos: $from.before(tableDepth),
    tableDepth,
    rowIndex: $from.index(tableDepth),
    columnIndex: $from.index(tableDepth + 1)
  };
}
function paragraphIdFactory(view) {
  let ids = /* @__PURE__ */ new Set();
  view.state.doc.descendants((node) => {
    typeof node.attrs.id == "string" && node.attrs.id && ids.add(node.attrs.id);
  });
  let serial = 0;
  return () => {
    let id = "";
    do
      id = `dve-cell-${++serial}`;
    while (ids.has(id));
    return ids.add(id), id;
  };
}
function emptyCell(nextId) {
  return schema.nodes.tableCell.create(null, schema.nodes.paragraph.create({ id: nextId() }));
}
function replacedTable(view, ctx, rows, caret) {
  let next = ctx.table.copy(Fragment.fromArray(rows)), transaction = view.state.tr.replaceWith(
    ctx.tablePos,
    ctx.tablePos + ctx.table.nodeSize,
    next
  );
  if (caret) {
    let [row, column] = caret, pos = row >= rows.length ? ctx.tablePos + next.nodeSize : ctx.tablePos + 2 + cellOffset(next, row, column);
    transaction.setSelection(Selection.near(transaction.doc.resolve(pos), 1));
  } else
    transaction.setSelection(
      tableCaret(transaction, next, ctx.tablePos, view.state.selection.$head)
    );
  dispatchTableEdit(view, transaction.scrollIntoView());
}
function cellOffset(table, row, column) {
  let offset = 0;
  for (let r = 0; r < row; r++) offset += table.child(r).nodeSize;
  for (let c = 0; c < column; c++) offset += table.child(row).child(c).nodeSize;
  return offset;
}
function selectedBounds(view, ctx) {
  let { table, tablePos, rowIndex, columnIndex } = ctx, bounds = {
    firstRow: rowIndex,
    lastRow: rowIndex,
    firstCol: columnIndex,
    lastCol: columnIndex
  };
  return table.forEach(
    (row, rowOffset, r) => row.forEach((cell, cellOffset2, c) => {
      let pos = tablePos + rowOffset + cellOffset2 + 2;
      view.state.selection.ranges.some(
        ({ $from, $to }) => $from.pos < pos + cell.nodeSize && $to.pos > pos
      ) && (bounds.firstRow = Math.min(bounds.firstRow, r), bounds.lastRow = Math.max(bounds.lastRow, r), bounds.firstCol = Math.min(bounds.firstCol, c), bounds.lastCol = Math.max(bounds.lastCol, c));
    })
  ), bounds;
}
function replaceWithParagraph(view, ctx) {
  let nextId = paragraphIdFactory(view), paragraph = schema.nodes.paragraph.create({ id: nextId() }), transaction = view.state.tr.replaceWith(
    ctx.tablePos,
    ctx.tablePos + ctx.table.nodeSize,
    paragraph
  );
  transaction.setSelection(Selection.near(transaction.doc.resolve(ctx.tablePos + 1))), dispatchTableEdit(view, transaction.scrollIntoView());
}
function canExecuteTableCommand(view, action, split) {
  if (action === "deleteTable") return canDeleteTable(view);
  let needsGrid = isGridCommand(action), merged = restructureContext(view, needsGrid);
  if (needsGrid || usesRestructure(merged))
    return !!(view.editable && merged && canRestructure(merged, action, split));
  let ctx = context(view), nested = ctx && view.state.selection.$from.node(ctx.tableDepth - 1).type.name === "tableCell";
  return !!(view.editable && ctx && !nested && ctx.table.attrs.structureEditable !== false);
}
function canDeleteTable(view) {
  let ctx = context(view) ?? tableAround(view), nested = ctx && view.state.selection.$from.node(ctx.tableDepth - 1).type === schema.nodes.tableCell;
  return !!(view.editable && ctx && !nested);
}
function tableAround(view) {
  let { $from } = view.state.selection;
  for (let depth = $from.depth; depth > 0; depth--)
    if ($from.node(depth).type === schema.nodes.table && depth > 0 && $from.depth >= depth + 2)
      return {
        table: $from.node(depth),
        tablePos: $from.before(depth),
        tableDepth: depth,
        rowIndex: $from.index(depth),
        columnIndex: $from.index(depth + 1)
      };
  return null;
}
function executeTableCommand(view, action, split) {
  if (!canExecuteTableCommand(view, action, split)) return false;
  if (isGridCommand(action) || action !== "deleteTable" && usesRestructure(restructureContext(view)))
    return executeRestructure(view, action, paragraphIdFactory(view), split);
  let ctx = context(view) ?? tableAround(view);
  if (!ctx) return false;
  if (action === "deleteTable")
    return replaceWithParagraph(view, ctx), true;
  let rows = Array.from({ length: ctx.table.childCount }, (_, index) => ctx.table.child(index)), { firstRow, lastRow, firstCol, lastCol } = selectedBounds(view, ctx), width = expectDefined(rows[0], "first table row").childCount, nextId = paragraphIdFactory(view);
  if (action === "deleteRow")
    return lastRow - firstRow + 1 === rows.length ? replaceWithParagraph(view, ctx) : replacedTable(
      view,
      ctx,
      rows.filter((_, index) => index < firstRow || index > lastRow),
      [firstRow, 0]
    ), true;
  if (action === "rowBefore" || action === "rowAfter") {
    let at2 = action === "rowAfter" ? lastRow + 1 : firstRow, added = schema.nodes.tableRow.create(
      null,
      Array.from({ length: width }, () => emptyCell(nextId))
    );
    return rows.splice(at2, 0, added), replacedTable(view, ctx, rows), true;
  }
  if (action === "deleteColumn")
    return lastCol - firstCol + 1 === width ? replaceWithParagraph(view, ctx) : replacedTable(
      view,
      ctx,
      rows.map(
        (row) => row.copy(
          Fragment.fromArray(
            Array.from({ length: row.childCount }, (_, index) => row.child(index)).filter(
              (_, index) => index < firstCol || index > lastCol
            )
          )
        )
      ),
      [0, Math.min(firstCol, width - (lastCol - firstCol + 1) - 1)]
    ), true;
  if (action !== "columnBefore" && action !== "columnAfter") return false;
  let at = action === "columnAfter" ? lastCol + 1 : firstCol;
  return replacedTable(
    view,
    ctx,
    rows.map((row) => {
      let cells = Array.from({ length: row.childCount }, (_, index) => row.child(index));
      return cells.splice(at, 0, emptyCell(nextId)), row.copy(Fragment.fromArray(cells));
    })
  ), true;
}

export { canExecuteTableCommand, cellEditTransaction, executeTableCommand, paragraphIdFactory, restructureContext, restructureWith, splitTarget, tableCommandUnavailableReason };
