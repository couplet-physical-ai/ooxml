/**
 * One dispatcher from a key press to the editor command handlers.
 *
 * `mapEditorKey` decides WHICH command a key means; before this module each
 * binding then carried its own ~30-case switch from that action to its
 * callbacks, under five differently named handler interfaces. The switch is
 * here now, keyed by the shared action names, so a new keymap action reaches
 * every binding the moment one handler is wired, and the "claim the key"
 * (`preventDefault`) rule is the same everywhere.
 *
 * What each command DOES stays in the binding: the handlers close over binding
 * state (Escape unwinds view state only the binding owns).
 *
 * @module render/editor-key-dispatch
 */
import type { ResolvedKeyboardCustomization } from './customization/customization-keymap.js';
import type { EditorKeyActionName, EditorKeyGuard, EditorKeyInput } from './editor-keymap.js';
/** The one named handler interface: one optional callback per keymap action. */
export type EditorKeyHandlers = {
    [Action in Exclude<EditorKeyActionName, 'nudge'>]?: () => void;
} & {
    /** Arrow keys with a selection: move it by (dx, dy) slide pixels. */
    nudge?: (dx: number, dy: number) => void;
    /** F5: start the show on its first slide (checked before the editor gates). */
    startShowFromBeginning?: () => void;
    /** Shift+F5: start the show on the current slide. */
    startShowFromCurrent?: () => void;
};
/** The event fields the dispatcher reads (a DOM `KeyboardEvent` satisfies it). */
export interface EditorKeyDispatchEvent extends EditorKeyInput {
    target?: EventTarget | null;
    composedPath?: () => EventTarget[];
    /** A control that already claimed the key (a menu's ArrowDown) keeps it. */
    defaultPrevented?: boolean;
    preventDefault(): void;
}
/**
 * The binding state the keymap gates on. The target flags are read from the
 * event when omitted.
 */
export interface EditorKeyDispatchState extends Partial<EditorKeyGuard> {
    /** The host's keyboard customisation (disabled / remapped commands). */
    keyboard?: ResolvedKeyboardCustomization | undefined;
    /** False turns F5 / Shift+F5 off (the host disabled the `presentMode` feature). */
    canStartShow?: boolean;
    /**
     * A slide show is running, so F5 does nothing. Defaults to `isPresenting`;
     * set it apart when the editor gate counts more modes as "not editing".
     */
    isShowRunning?: boolean;
    /**
     * Actions another listener owns (for example slide paging handled by the
     * root navigation keymap): neither dispatched nor claimed.
     */
    passThrough?: readonly EditorKeyActionName[];
}
/** What a key press did: an editor action, a show start, or nothing. */
export type EditorKeyDispatchResult = EditorKeyActionName | 'startShowFromBeginning' | 'startShowFromCurrent' | null;
/**
 * Resolve `event` through the shared (customised) keymap and call the matching
 * handler.
 *
 * F5 / Shift+F5 are checked first when a start handler is wired: PowerPoint
 * starts the show with the caret in a text box and on a read-only host, both of
 * which the editor keymap gates against. Every other resolved action is claimed
 * (`preventDefault`) even when its handler is omitted, so a chord the editor
 * owns never leaks to the browser; list an action in `passThrough` to leave it
 * to another listener instead. Selection cycling goes into the slide, and
 * Escape with nothing selected comes back out (`slide-keyboard-focus`).
 */
export declare function dispatchEditorKey(event: EditorKeyDispatchEvent, state: EditorKeyDispatchState, handlers: EditorKeyHandlers): EditorKeyDispatchResult;
//# sourceMappingURL=editor-key-dispatch.d.ts.map