import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function pivotFieldsPaneOpen(ctx: EditorContext): boolean;
export declare function togglePivotFieldsPane(ctx: EditorContext, opener?: Element): Promise<void>;
/**
 * The PivotTable Fields pane, loaded on first use. As in Excel it opens when the active cell
 * enters a PivotTable and closes when it leaves, until the user closes it (the X, or Field List
 * again); Field List brings the automatic behaviour back.
 */
export declare function createPivotFieldsPaneSlot(ctx: EditorContext): {
    element: HTMLElement;
    refresh(): void;
};
