import { formulaToR1C1, formulaFromR1C1, formatRange } from 'ooxml-core/xlsx';

// src/xlsx/dialogs/reference-style.ts
function usesR1C1(ctx) {
  return ctx.workbook()?.refMode === "R1C1";
}
function formulaShown(ctx, formula, base) {
  return `=${usesR1C1(ctx) ? formulaToR1C1(formula, base) : formula}`;
}
function formulaTyped(ctx, text, base) {
  let formula = text.trim().replace(/^=/, "");
  return usesR1C1(ctx) ? formulaFromR1C1(formula, base) : formula;
}
function r1c1Base(ctx) {
  return usesR1C1(ctx) ? ctx.selection.get().active : void 0;
}
function rangeShown(ctx, range) {
  let text = formatRange(range);
  return usesR1C1(ctx) ? referenceShown(ctx, text.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2")) : text;
}
function referenceShown(ctx, reference) {
  return usesR1C1(ctx) && reference ? formulaToR1C1(reference, ctx.selection.get().active) : reference;
}
function referenceTyped(ctx, text) {
  let value = text.trim().replace(/^=/, "");
  return usesR1C1(ctx) && value ? formulaFromR1C1(value, ctx.selection.get().active) : value;
}
function absolute(reference) {
  let bang = reference.lastIndexOf("!"), cells = reference.slice(bang + 1).replace(/\$?([A-Z]+)\$?(\d+)/g, "$$$1$$$2");
  return reference.slice(0, bang + 1) + cells;
}
function referenceListShown(ctx, references, separator) {
  return references.map((reference) => usesR1C1(ctx) ? referenceShown(ctx, absolute(reference)) : reference).join(separator);
}
function referenceListTyped(ctx, text, separator) {
  return usesR1C1(ctx) ? text.trim().replace(/^=/, "").split(/[\s,;]+/).filter(Boolean).map((reference) => referenceTyped(ctx, reference)).join(separator) : text;
}
function rangesAnchor(ranges) {
  let row = 1 / 0, col = 1 / 0;
  for (let range of ranges)
    row = Math.min(row, range.start.row, range.end.row), col = Math.min(col, range.start.col, range.end.col);
  return Number.isFinite(row) ? { row, col } : { row: 0, col: 0 };
}

export { formulaShown, formulaTyped, r1c1Base, rangeShown, rangesAnchor, referenceListShown, referenceListTyped, referenceShown, referenceTyped, usesR1C1 };
