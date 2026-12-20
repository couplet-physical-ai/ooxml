/**
 * Shared model for the title bar and quick-access strip (`pptx-ui-title-bar`).
 *
 * Five bindings hand-built this row and drifted on gating, ordering, tooltips
 * and icons (#394). The element owns the markup and the rules below; hosts own
 * every effect (saving, history, command dispatch, Find & Replace).
 *
 * Decisions, applied identically everywhere:
 * - Order: Save, Undo, Redo (catalog order, each individually gated), then the
 *   other configured commands in the order File > Options lists them.
 * - Gating: AutoSave, strip, status and search show only while `editing`;
 *   the strip also needs `quickAccess.visible`. `showSave` hides Save, and
 *   `showUndo`/`showRedo` hide those two (host `hiddenActions`).
 * - Tooltip: every strip button has `aria-label` = its label and `title` =
 *   `screenTip(tooltip)`; Undo/Redo name the pending action when known.
 * - Placement: `titleBar` renders the whole row (the extras only while the
 *   position is `above`); `belowRibbon` renders just the extras row.
 */
import type { CommandSearchEntry } from './command-search.js';
import type { QuickAccessPosition } from './options/viewer-options.js';
import type { TitleBarAutosaveState } from './title-bar.js';
import type { ToolbarActionId } from './toolbar-actions.js';
export type TitleBarTranslate = (key: string, params?: Record<string, string | number>) => string;
export type TitleBarPlacement = 'titleBar' | 'belowRibbon';
export type TitleBarTone = 'idle' | 'saving' | 'error';
/** Identifier of a strip button. Catalog ids; Save, Undo and Redo are dedicated. */
export type TitleBarCommandId = string;
export interface TitleBarAutosaveView {
    enabled: boolean;
    /** Default true. False renders the switch inert (host policy `autosave: false`). */
    toggleAvailable?: boolean;
    /** Translation key from `resolveTitleBarStatusKey`. */
    statusKey: string;
    /** Colour of the status text; only meaningful while `enabled`. */
    tone?: TitleBarTone;
}
export interface TitleBarHistoryState {
    canUndo: boolean;
    canRedo: boolean;
    /** Description of the pending action, e.g. "Delete shape". */
    undoLabel?: string | null;
    redoLabel?: string | null;
    /** Default true. Maps to `hiddenActions: ['undo']`. */
    showUndo?: boolean;
    /** Default true. Maps to `hiddenActions: ['redo']`. */
    showRedo?: boolean;
}
export interface TitleBarQuickAccessView {
    visible: boolean;
    position: QuickAccessPosition;
    showCommandLabels: boolean;
    /** Ordered catalog ids (File > Options > Quick Access Toolbar). */
    commandIds: readonly string[];
}
export interface TitleBarViewState {
    /** Edit mode with an editable deck. Gates AutoSave, the strip, status and search. */
    editing: boolean;
    /** Whether the command search shows; hosts pass `editing`. */
    searchVisible: boolean;
    /** Options > General > "Collapse the search box by default". */
    searchCollapsed?: boolean;
    /** Display name; the translated default shows when empty. */
    fileName?: string;
    autosave: TitleBarAutosaveView;
    history: TitleBarHistoryState;
    /** Default true. */
    showSave?: boolean;
    quickAccess: TitleBarQuickAccessView;
    /** Search catalogue; defaults to the shared `COMMAND_SEARCH_ENTRIES`. */
    commands?: readonly CommandSearchEntry[];
    /** Default true. False drops the "Find in Slides" fallback row. */
    contentSearch?: boolean;
    /** ScreenTip rule (Options > General); returning undefined suppresses the title. */
    screenTip?: (label: string) => string | undefined;
    translate?: TitleBarTranslate;
}
/** Detail of `command-search`: a chosen catalogue command, or content search. */
export interface TitleBarSearchDetail {
    query: string;
    /** Present when a catalogue command was chosen; absent means "search content". */
    command?: string;
}
export interface TitleBarEventDetails {
    'toggle-autosave': null;
    save: null;
    undo: null;
    redo: null;
    'quick-command': {
        id: TitleBarCommandId;
    };
    'command-search': TitleBarSearchDetail;
}
export declare const TITLE_BAR_DEDICATED_IDS: readonly ['save', 'undo', 'redo'];
/** One resolved strip button, in display order. */
export interface TitleBarStripItem {
    id: TitleBarCommandId;
    icon: string;
    labelKey: string;
    dedicated: boolean;
}
/**
 * The strip's buttons for one placement. Unknown ids are dropped and duplicates
 * collapse, so a stale options file cannot render an unlabeled button.
 */
export declare function resolveTitleBarStrip(state: TitleBarViewState, placement: TitleBarPlacement): TitleBarStripItem[];
/** Tone for the status text from the autosave engine state (idle unless enabled). */
export declare function titleBarTone(enabled: boolean, state: string | undefined): TitleBarTone;
/** What every binding already knows; buildTitleBarState turns it into the element state. */
export interface TitleBarHostInput {
    /** Edit mode with an editable deck (hosts compute this once). */
    editing: boolean;
    fileName?: string;
    isDirty: boolean;
    autosaveState?: TitleBarAutosaveState;
    /** Reason code while autosaveState is 'disabled'. */
    autosaveReason?: string;
    autosaveEnabled: boolean;
    /** Default true; false when the host passed autosave: false. */
    autosaveToggleAvailable?: boolean;
    canUndo: boolean;
    canRedo: boolean;
    undoLabel?: string | null;
    redoLabel?: string | null;
    hiddenActions?: readonly ToolbarActionId[];
    /** Default true; React hides Save when the host gives no save handler. */
    showSave?: boolean;
    /** Options > General > "Collapse the search box by default". */
    searchCollapsed?: boolean;
    quickAccess: TitleBarQuickAccessView;
    commands?: readonly CommandSearchEntry[];
    contentSearch?: boolean;
    screenTip?: (label: string) => string | undefined;
    translate: TitleBarTranslate;
}
/** The one place the title bar's gating table and status rule live. */
export declare function buildTitleBarState(input: TitleBarHostInput): TitleBarViewState;
//# sourceMappingURL=title-bar-state.d.ts.map