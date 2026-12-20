/**
 * Shared models for the slide-show chrome (#386): the floating show toolbar
 * (`pptx-ui-present-toolbar`) and the presenter console strip
 * (`pptx-ui-presenter-console`). Both were hand-built five times from the same
 * inventories (`PRESENT_TOOLBAR_CONTROLS`, `PRESENTER_CONSOLE_CONTROLS`). The
 * elements own markup, the colour palettes, the elapsed readout and gating; hosts
 * own every effect (navigation, tools, blackout, zoom, the audience window).
 */
import type { ChromeTranslate } from './chrome-controls-state.js';
import type { PresentationBlackout } from './presentation-blackboard.js';
import type { PresentationPointerTool, PresentationSnapshot } from './presentation-session-types.js';
import type { ShowAutoAdvanceState } from './show-auto-advance.js';
export type PresentToolbarTool = Exclude<PresentationPointerTool, 'none'>;
export interface PresentToolbarViewState {
    /** Zero-based slide on screen. */
    current: number;
    total: number;
    /** The armed annotation tool; `none` leaves every tool unpressed. */
    tool: PresentationPointerTool;
    penColor: string;
    highlighterColor: string;
    /** Ink on any slide of the show (what leaving the show offers to keep). */
    hasAnnotations: boolean;
    /**
     * Ink on the slide on screen: enables Erase All Ink on Slide, which clears that slide only.
     * Omitted, the button follows `hasAnnotations`.
     */
    hasSlideAnnotations?: boolean;
    /** With the pen, marks the Blackboard toggle active (`isBlackboardActive`). */
    blackout: PresentationBlackout;
    /**
     * The timed advance of the slide on screen (`showAutoAdvanceState`). Draws the
     * Pause / Resume button; omitted when the slide has no timing.
     */
    autoAdvance?: ShowAutoAdvanceState | undefined;
    /** Show the presenter-view toggle (default false). */
    presenterViewVisible?: boolean;
    presenterViewActive?: boolean;
    /** Epoch ms the show started. The element ticks the readout; null shows 00:00. */
    startTime: number | null;
    translate?: ChromeTranslate;
}
export type PresentToolbarIntent = {
    id: 'move';
    direction: 1 | -1;
}
/** The clicked tool; the host decides whether re-selecting it disarms it. */
 | {
    id: 'tool';
    tool: PresentToolbarTool;
}
/** A swatch pick; the host sets the colour and arms that tool. */
 | {
    id: 'color';
    tool: 'pen' | 'highlighter';
    color: string;
}
/** Pause or resume the timed advance. */
 | {
    id: 'autoAdvance';
} | {
    id: 'blackboard';
} | {
    id: 'clear';
} | {
    id: 'presenterView';
} | {
    id: 'end';
};
/** Whether the Blackboard toggle reads as pressed for a toolbar state. */
export declare function presentToolbarBlackboardActive(state: Pick<PresentToolbarViewState, 'blackout' | 'tool'>): boolean;
export interface PresenterConsoleViewState {
    /** Ids of toggles that read as on (and the resume / close-window variants). */
    active: readonly string[];
    /** Ids of controls that are disabled. */
    disabled: readonly string[];
    /**
     * The slots to render, in inventory order (unlisted slots are left out of
     * the strip). Omitted, the whole strip renders. The phone console shows only
     * its ink tools (`MOBILE_PRESENTER_INK_CONTROLS`).
     */
    controls?: readonly string[];
    translate?: ChromeTranslate;
}
export interface PresenterConsoleIntent {
    /** A `PRESENTER_CONSOLE_CONTROLS` id. */
    id: string;
}
/**
 * Which console slots are on or disabled for a snapshot. One rule for all five
 * bindings: Zoom in reads active while zoomed past 100%, the blackout and tool
 * toggles follow the snapshot, and Swap displays needs the audience window.
 */
export declare function presenterConsoleViewState(snapshot: PresentationSnapshot, audienceOpen: boolean): Pick<PresenterConsoleViewState, 'active' | 'disabled'>;
/** What activating a console slot asks the host to do. */
export type PresenterConsoleAction = {
    kind: 'timer-toggle' | 'timer-reset' | 'all-slides' | 'zoom-reset' | 'captions' | 'audience' | 'swap-displays' | 'end';
} | {
    kind: 'zoom';
    direction: 1 | -1;
}
/** The tool to arm, or `none` when the active tool was clicked again. */
 | {
    kind: 'pointer';
    tool: PresentationPointerTool;
}
/** The blackout to apply, or `none` when the active one was clicked again. */
 | {
    kind: 'blackout';
    value: PresentationBlackout;
};
/** Resolve a console slot activation against the snapshot; null for an unknown id. */
export declare function presenterConsoleAction(id: string, snapshot: PresentationSnapshot): PresenterConsoleAction | null;
//# sourceMappingURL=present-controls-state.d.ts.map