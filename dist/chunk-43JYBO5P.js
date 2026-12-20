import { pivotTableAt, pivotShareable } from 'ooxml-core/xlsx';
import { target, editing } from 'ooxml-core/xlsx/ui';

// src/xlsx/commands/pivot-availability.ts
var tooLargeReason = "This PivotTable is too large to share. Stop sharing to edit it.";
function selectedPivot(ctx) {
  if (ctx.selection.get().drawing !== void 0) return;
  let t = target(ctx), pivot = t ? pivotTableAt(t.ws, t.active) : void 0;
  return t && pivot ? { t, pivot } : void 0;
}
function unsharedPivot(ctx) {
  if (!ctx.collaborationActive?.()) return false;
  let pivot = selectedPivot(ctx)?.pivot;
  return !!pivot && !pivotShareable(pivot);
}
function assertPivotEditingAvailable(ctx) {
  if (unsharedPivot(ctx)) throw new Error(tooLargeReason);
}
function pivotEditing(command) {
  return editing({
    ...command,
    enabled: (ctx) => !unsharedPivot(ctx) && (command.enabled?.(ctx) ?? true),
    unavailable: (ctx) => unsharedPivot(ctx) ? tooLargeReason : command.unavailable
  });
}

export { assertPivotEditingAvailable, pivotEditing, selectedPivot };
