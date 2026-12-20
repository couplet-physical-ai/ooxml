import { activeRef, selectionRef, target, formatCellsState, sheetLocked } from 'ooxml-core/xlsx/ui';

// src/xlsx/host-workflows.ts
function canEditNow(core) {
  return !!(core.host.isConnected && core.session && !core.readOnly && !core.loading);
}
function commitPending(core) {
  if (!core.host.isConnected) return false;
  let grid = core.ctx.grid();
  return !grid?.isEditing() || grid.commitEdit() ? true : (core.editError || core.ctx.emit("validation-error", {
    message: core.ctx.t("The current cell edit failed validation."),
    ref: activeRef(core.selection.get())
  }), false);
}
function actionContext(core) {
  let current = core.selection.get();
  return {
    sheet: core.activeSheet,
    sheetName: core.workbook?.sheets[core.activeSheet]?.name ?? "",
    selection: selectionRef(current),
    activeCell: activeRef(current)
  };
}
function formatCellsOperations(core) {
  let allowed = () => canEditNow(core) && !sheetLocked(core.ctx, "formatCells");
  return {
    getState: () => formatCellsState(core.workbook, core.activeSheet, core.selection.get().ranges),
    canApply: allowed,
    apply(patch) {
      if (!allowed() || !commitPending(core)) return false;
      let t = target(core.ctx);
      return !t || !allowed() ? false : (t.session.batch("Format Cells", () => t.session.applyStyle(t.sheet, t.ranges, patch)), core.requestRender(), true);
    }
  };
}

export { actionContext, canEditNow, commitPending, formatCellsOperations };
