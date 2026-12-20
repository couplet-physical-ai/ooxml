/**
 * `EditPointsSession`: the whole Edit Points interaction as a framework-free
 * state machine. A binding creates one when the user picks Edit Points,
 * forwards pointer / context-menu / key events to it in SLIDE coordinates with
 * the target string it read off the hit shape, draws `view()`, and applies the
 * element patches it receives through `onCommit` (each is one undo step).
 *
 * Gestures (matching PowerPoint):
 *  - drag a vertex to move it; drag a handle to reshape the curve; drag a
 *    segment to bend it (a straight segment becomes a curve);
 *  - Ctrl+click a segment to add a point, Ctrl+click a vertex to delete it;
 *  - right-click a vertex or segment for the command menu;
 *  - Delete / Backspace removes the selected vertex;
 *  - Escape (or a click away from the shape) leaves the mode.
 *
 * The session keeps its own local frame (the element box when it began) for
 * its whole life, so repeated commits that re-anchor the element never make
 * the geometry drift. If the element changes underneath it (undo, a remote
 * edit), `reconcile` reloads from the element.
 *
 * @module render/edit-points/edit-points-session
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { EditPointsCommandId } from './edit-points-menu.js';
import type { EditPointsContextMenuInput, EditPointsPointerInput, EditPointsSessionOptions } from './edit-points-session-types.js';
import type { EditGeometry } from './edit-points-types.js';
import type { EditPointsView } from './edit-points-view.js';
export declare class EditPointsSession {
    private readonly options;
    readonly elementId: string;
    private frame;
    private geometry;
    private selected;
    private drag;
    private menu;
    private signature;
    private ended;
    /** Where on the right-clicked segment the menu was opened (for Add Point). */
    private menuParam;
    constructor(element: PptxElement, options: EditPointsSessionOptions);
    /** The current geometry (local frame). Exposed for tests and previews. */
    get currentGeometry(): EditGeometry;
    /** Whether the session has ended. */
    get isEnded(): boolean;
    /** The descriptor to draw at editor zoom `scale`. */
    view(scale?: number): EditPointsView;
    /** Reload from `element` when it changed other than through this session. */
    reconcile(element: PptxElement): void;
    private changed;
    private local;
    /** Returns `false` when the press ended the session (a click away). */
    pointerDown(input: EditPointsPointerInput): boolean;
    pointerMove(input: EditPointsPointerInput): void;
    pointerUp(input?: EditPointsPointerInput): void;
    /** Open the menu for a right-click. Returns whether a menu opened. */
    contextMenu(input: EditPointsContextMenuInput): boolean;
    /** Close the menu without running anything. */
    closeMenu(): void;
    /** Run a menu command against the target the menu was opened on. */
    runCommand(id: EditPointsCommandId): void;
    private apply;
    /** Returns whether the key was consumed. */
    keyDown(key: string): boolean;
    /** End the session, committing a drag still in flight. */
    exit(): void;
    private commit;
}
//# sourceMappingURL=edit-points-session.d.ts.map