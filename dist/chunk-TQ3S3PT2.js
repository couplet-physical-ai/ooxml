// src/xlsx/drawing-selection.ts
function selectedDrawings(ctx) {
  let selection = ctx.selection.get();
  return selection.sheet !== ctx.activeSheet() || selection.drawing === void 0 ? [] : selection.drawings ?? [selection.drawing];
}
function setDrawingSelection(ctx, indices) {
  ctx.selection.set({ drawing: indices.at(-1), drawings: indices });
}
function selectDrawing(ctx, index, toggle) {
  let current = toggle ? selectedDrawings(ctx) : [];
  setDrawingSelection(
    ctx,
    current.includes(index) ? current.filter((item) => item !== index) : [...current, index]
  );
}
function selectedGroupChild(ctx) {
  let selection = ctx.selection.get(), drawings = selectedDrawings(ctx);
  return selection.groupChild?.length && drawings.length === 1 && drawings[0] !== void 0 ? { drawing: drawings[0], path: selection.groupChild } : void 0;
}
function selectGroupChild(ctx, drawing, path) {
  ctx.selection.set({ drawing, drawings: [drawing], groupChild: path });
}

export { selectDrawing, selectGroupChild, selectedDrawings, selectedGroupChild, setDrawingSelection };
