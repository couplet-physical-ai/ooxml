/**
 * Menu data and the pure helpers both menu modes share. Moved from pptx-viewer
 * (`web-components/context-menu-model.ts`, `render/flyout-position.ts`).
 */
/** One row of a controlled menu. Hosts decide `id`, wording, gating and what activation does. */
export interface OfficeMenuItem {
    /** Stable command id, echoed by the request event. */
    id: string;
    /** Translated visible label. */
    label: string;
    /** Draw a rule before this row. */
    separatorBefore?: boolean;
    /** Group heading shown before this row; the row and the ones after it join that group. */
    heading?: string;
    /** Destructive command (Delete): tinted. */
    danger?: boolean;
    /** Offered but unavailable: announced and drawn dim, skipped by the arrow keys. */
    disabled?: boolean;
    /** A toggle (Grid, Ruler) in this state; omitted for one-shot commands. */
    checked?: boolean;
    /** A registered icon drawn before the label. */
    icon?: string;
    /** Tooltip, for example why a disabled row is unavailable. */
    title?: string;
    /** Shortcut hint shown at the trailing edge (Ctrl+C); also its `aria-keyshortcuts`. */
    shortcut?: string;
}
/** Everything a controlled menu needs to draw. */
export interface OfficeMenuState {
    /** Pointer position, in viewport pixels; the menu clamps itself into the window. */
    x: number;
    y: number;
    /** Accessible name. */
    label: string;
    items: readonly OfficeMenuItem[];
    /** Test-hook attributes copied onto the host (names matching the element's `markerPattern`). */
    markers?: readonly string[];
    /** Stacking order; the `--office-z-popover` token applies when omitted. */
    zIndex?: number;
    /** Move focus onto the first enabled command on open. Default true. */
    autoFocus?: boolean;
}
export type OfficeMenuCloseReason = 'escape' | 'outside' | 'tab';
export declare const EMPTY_MENU_STATE: OfficeMenuState;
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
/** Where a flyout wants to sit, how big it is, and what it must fit inside. */
export interface FlyoutPositionInput {
    /** Anchor point in viewport coordinates (a pointer event's clientX/Y). */
    x: number;
    y: number;
    /** Measured size; zero means "not measured yet". */
    width: number;
    height: number;
    /** The box it must stay inside, normally the window's inner size. */
    viewportWidth: number;
    viewportHeight: number;
    /** Gap kept from every edge, in px. Default 8. */
    margin?: number;
}
/**
 * The top-left corner keeping a pointer-anchored flyout fully on screen. Flips inwards at the
 * right and bottom edges, as desktop menus do, and never returns a negative coordinate, so a
 * flyout larger than the viewport stays reachable from the top.
 */
export declare function clampFlyoutPosition(input: FlyoutPositionInput): {
    left: number;
    top: number;
};
