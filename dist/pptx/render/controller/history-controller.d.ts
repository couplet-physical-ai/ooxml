/**
 * The undo/redo history controller every binding uses.
 *
 * Before this module each binding wrapped the core `EditorHistory` stack its
 * own way (React kept a second, hand-written stack), and the default depth had
 * drifted to 100 in two bindings and 120 in two others. This controller is the
 * one place that owns the stack, its default depth
 * ({@link DEFAULT_EDITOR_HISTORY_DEPTH}) and the observable flags the chrome
 * reads (`canUndo`, `canRedo`, the two labels), following the controller
 * convention in `./controller`.
 *
 * Snapshots follow the core's pre-mutation model: `record` takes the state
 * from BEFORE the edit, and the caller passes already-cloned values.
 *
 * @module render/controller/history-controller
 */
import type { UndoRedoResult } from 'ooxml-core/pptx/editor/render/editor-history';
import type { CollaborationHistory } from './collaboration-history.js';
import type { PptxController } from './controller.js';
/** What the chrome reads from the history (Undo/Redo buttons, tooltips). */
export interface EditorHistoryState {
    readonly canUndo: boolean;
    readonly canRedo: boolean;
    /** The action Undo would revert; undefined when none or unlabelled. */
    readonly undoLabel: string | undefined;
    /** The action Redo would re-apply; undefined when none or unlabelled. */
    readonly redoLabel: string | undefined;
    /** Entries on the undo stack. */
    readonly depth: number;
    /** The maximum number of undo entries kept. */
    readonly maxDepth: number;
    /** Counts committed edits: every record, and every undo or redo that applied. */
    readonly revision: number;
}
/** Options for {@link createEditorHistoryController}. */
export interface EditorHistoryControllerOptions {
    /** Maximum undo depth; defaults to {@link DEFAULT_EDITOR_HISTORY_DEPTH}. */
    maxDepth?: number;
}
/** The shared undo/redo stack plus its observable state. */
export interface EditorHistoryController<T> extends PptxController<EditorHistoryState> {
    /** Push the pre-edit `snapshot` and clear the redo stack. */
    record(snapshot: T, label?: string): void;
    /** Step back: stores `current` for redo and returns the entry to restore. */
    undo(current: T): UndoRedoResult<T> | undefined;
    /** Step forward: stores `current` for undo and returns the entry to restore. */
    redo(current: T): UndoRedoResult<T> | undefined;
    /** Drop both stacks (a new document was loaded). */
    clear(): void;
    /**
     * Drop every undo and redo step that would bring back a state `reaches` matches, with the
     * steps behind it (the core `EditorHistory.forget`): after a change the stack cannot reverse,
     * such as a Slide Master view command that removed a layout from the package.
     */
    forget(reaches: (snapshot: T) => boolean): void;
    /** Apply File > Options "Maximum number of undos"; trims the oldest entries. */
    setMaxDepth(maxDepth: number): void;
    /**
     * Route Undo and Redo through a room's own history while one is attached (`null` detaches).
     * The room history reverts only this editor's operations in the shared document, so a
     * participant's later edit survives. While attached, `undo` and `redo` return `undefined`
     * (nothing to restore: the document observer applies the result) and `record` is ignored.
     * Returns the detach function.
     */
    attachCollaboration(history: CollaborationHistory | null): () => void;
}
/** Build a history controller over the core `EditorHistory` stack. */
export declare function createEditorHistoryController<T>(options?: EditorHistoryControllerOptions): EditorHistoryController<T>;
//# sourceMappingURL=history-controller.d.ts.map