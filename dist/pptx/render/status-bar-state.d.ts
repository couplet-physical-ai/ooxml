import type { ToolbarActionId } from './toolbar-actions.js';
import type { SaveProgressStatus } from './controller/save-progress-controller.js';
import type { DeckWebfontProgress } from './deck-webfont-readiness.js';
export type StatusBarTranslate = (key: string, params?: Record<string, string | number>) => string;
/** Public intent ids. Hosts map them to their native handlers. */
export type StatusBarControlId = 'notes' | 'normal' | 'sorter' | 'slideShow' | 'zoomOut' | 'zoomFit' | 'zoomIn';
export type StatusBarSaveKind = 'idle' | 'saving' | 'error';
export type StatusBarViewMode = 'normal' | 'sorter' | 'slideShow';
export interface StatusBarViewState {
    slideCount: number;
    /** Zero-based active slide; clamped into range for display. */
    activeSlideIndex: number;
    /** Already-translated save indicator, see {@link resolveStatusBarSave}. */
    saveText: string;
    saveKind?: StatusBarSaveKind;
    /** Polite announcement of a save in progress, throttled; empty when none runs. */
    saveAnnouncement?: string;
    /** Omit to hide the whole zoom cluster. */
    zoomPercent?: number;
    showNotes?: boolean;
    notesExpanded?: boolean;
    /** Default true. False drops the Normal / Sorter / Slide Show cluster. */
    showViewModes?: boolean;
    /** Default true. */
    showSorter?: boolean;
    /** Default true. */
    showSlideShow?: boolean;
    /** The pressed view button; omit when none is active. */
    viewMode?: StatusBarViewMode;
    /** Already-translated "Downloading fonts" text while the deck's webfonts download. */
    fontText?: string;
    /** The families being downloaded, for the item's tooltip. */
    fontTitle?: string;
    translate?: StatusBarTranslate;
}
export type StatusBarIntent = {
    id: StatusBarControlId;
};
export interface StatusBarAutosave {
    state: 'idle' | 'disabled' | 'saving' | 'saved' | 'error';
    /** Epoch ms of the last successful save; "saved" without it reads as dirty/all-saved. */
    timestamp?: number;
}
/** Keep save progress and failures visible, but never let a recovery copy mask unsaved edits. */
export declare function resolveStatusBarSave(t: StatusBarTranslate, autosave: StatusBarAutosave | undefined, dirty: boolean, now?: number, progress?: SaveProgressStatus): {
    text: string;
    kind: StatusBarSaveKind;
    announcement?: string;
};
/** Map a viewer mode string to the pressed view button (unknown modes press none). */
export declare function statusBarViewMode(mode: string | undefined, sorterOpen?: boolean): StatusBarViewMode | undefined;
/** What a host knows about its viewer; {@link statusBarState} derives the bar from it. */
export interface StatusBarHostState {
    slideCount: number;
    /** Zero-based active slide. */
    activeSlideIndex: number;
    dirty: boolean;
    /** The autosave engine's state; undefined when the host has none. */
    autosave?: StatusBarAutosave | undefined;
    /** Undefined when the host has no zoom. */
    zoomPercent?: number | undefined;
    notesExpanded?: boolean | undefined;
    /** The pressed view, see {@link statusBarViewMode}; undefined when none is active. */
    viewMode?: StatusBarViewMode | undefined;
    /**
     * Controls the host has a handler for; each defaults to true. A control without one is
     * hidden (`viewModes` drops the whole Normal / Sorter / Slide Show cluster).
     */
    handles?: Partial<Record<'notes' | 'viewModes' | 'sorter' | 'slideShow', boolean>>;
    /** The host's `hiddenActions`: `zoom`, `notes` and `fullscreen` (the Slide Show button). */
    hiddenActions?: readonly ToolbarActionId[] | undefined;
    translate: StatusBarTranslate;
    /** A save to the host's storage in progress, see `saveProgressStatus`. */
    saveProgress?: SaveProgressStatus | undefined;
    /**
     * The deck's webfont download (the host's `prepareDeckWebfonts` progress);
     * shown while it runs after the deck is already on screen.
     */
    fontProgress?: DeckWebfontProgress | null | undefined;
    /** Clock for the "Saved n minutes ago" text; defaults to now. */
    now?: number;
}
/** The status bar's state for a host: save text, gating and translation in one place. */
export declare function statusBarState(host: StatusBarHostState): StatusBarViewState;
/** A host's handler per status bar control; a control without one does nothing. */
export type StatusBarIntentHandlers = Partial<Record<StatusBarControlId, () => void>>;
/** Route the bar's `status-request` event to the host's handler for its control. */
export declare function dispatchStatusBarIntent(event: Event, handlers: StatusBarIntentHandlers): void;
//# sourceMappingURL=status-bar-state.d.ts.map