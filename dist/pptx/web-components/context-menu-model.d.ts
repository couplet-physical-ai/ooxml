/** Layer for menus over the editor chrome. Above panels, below nothing the editor owns. */
export declare const CONTEXT_MENU_EDITOR_LAYER = 9000;
/** Layer for menus over a running slide show; above every binding's presentation overlay. */
export declare const CONTEXT_MENU_PRESENTATION_LAYER = 2147483001;
/** One row of a context menu. Hosts decide `id`, wording, gating and what activation does. */
export interface ContextMenuViewItem {
    /** Stable command id, echoed by `menu-request`. */
    id: string;
    /** Already-translated visible label. */
    label: string;
    /** Draw a rule before this row. */
    separatorBefore?: boolean;
    /** Group heading shown before this row; the row and the ones after it join that group. */
    heading?: string;
    /** Destructive command (Delete): tinted. */
    danger?: boolean;
    /** Offered but unavailable: announced and drawn dim, skipped by arrow keys. */
    disabled?: boolean;
    /** A toggle (Grid and Guides, Ruler) in this state; omitted for one-shot commands. */
    checked?: boolean;
}
/** Everything the controlled element needs to draw one menu. */
export interface ContextMenuViewState {
    /** Pointer position, in viewport pixels. The element clamps it into the window. */
    x: number;
    y: number;
    /** Accessible name of the menu. */
    label: string;
    items: readonly ContextMenuViewItem[];
    /**
     * Test-hook attributes copied onto the host element (`data-pptx-context-menu`,
     * `data-pptx-canvas-context-menu`, ...). Only `data-pptx-*` names are accepted.
     */
    markers?: readonly string[];
    /** Stacking order; defaults to {@link CONTEXT_MENU_EDITOR_LAYER}. */
    zIndex?: number;
    /** Move focus onto the first command on open. Default true. */
    autoFocus?: boolean;
}
export type ContextMenuCloseReason = 'escape' | 'outside' | 'tab';
export interface ContextMenuRequestDetail {
    id: string;
}
export interface ContextMenuCloseDetail {
    reason: ContextMenuCloseReason;
}
export declare const EMPTY_CONTEXT_MENU_STATE: ContextMenuViewState;
/** Index of the next enabled row from `from` in `step` direction, wrapping; -1 if none. */
export declare function nextEnabledIndex(items: readonly {
    disabled?: boolean;
}[], from: number, step: 1 | -1): number;
/**
 * Type-ahead target: the next enabled row after `from` whose label starts with `query`.
 * Repeating one character cycles through the rows that start with it.
 */
export declare function typeAheadIndex(items: readonly {
    label: string;
    disabled?: boolean;
}[], from: number, query: string): number;
export declare function isMarkerName(name: string): boolean;
//# sourceMappingURL=context-menu-model.d.ts.map