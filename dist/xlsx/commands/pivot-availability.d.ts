import { editing, type EditorContext } from 'ooxml-core/xlsx/ui';
/** The PivotTable under the active cell, when no drawing is selected. */
export declare function selectedPivot(ctx: EditorContext): {
    t: import("ooxml-core/xlsx/ui").Target;
    pivot: import("ooxml-core/xlsx").PivotTable;
} | undefined;
export declare function assertPivotEditingAvailable(ctx: EditorContext): void;
export declare function pivotEditing(command: Omit<Parameters<typeof editing>[0], 'unavailable'> & {
    unavailable?: string;
}): import("ooxml-core/xlsx/ui").Command;
