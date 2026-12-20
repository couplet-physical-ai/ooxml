import type { Doc, UndoManager } from 'yjs';
import type { PptxController } from './controller.js';
export interface CollaborationHistoryState {
    readonly canUndo: boolean;
    readonly canRedo: boolean;
}
/** A room's local operations, never transactions received from another peer. */
export interface CollaborationHistory extends PptxController<CollaborationHistoryState> {
    undo(): void;
    redo(): void;
    /** Prevent the next operation from merging with the preceding one. */
    stopCapturing(): void;
    clear(): void;
    destroy(): void;
}
/** What decides whether local edits are being written into the room. */
export interface CollaborationHistoryReadiness {
    hasDoc: boolean;
    /** A host-owned document stays editable while offline. */
    external: boolean;
    connected: boolean;
    synced: boolean;
    viewer: boolean;
}
/**
 * Undo goes through the room only while this editor's edits reach it: otherwise an offline or
 * read-only edit would be missing from the room history and could not be undone.
 */
export declare function collaborationHistoryReady(state: CollaborationHistoryReadiness): boolean;
/** Where a room's history plugs in: the editor history controller. */
export interface CollaborationHistoryTarget {
    attachCollaboration(history: CollaborationHistory | null): () => void;
}
/**
 * Give `target` a history over `doc` for as long as the returned release has not run. `loadYjs`
 * must resolve the same Yjs instance that built `doc`; a build without `UndoManager` leaves the
 * local stack in charge. Both an owned room and a host-owned document go through this, so every
 * binding wires collaboration undo with the one call.
 */
export declare function bindCollaborationHistory(target: CollaborationHistoryTarget, doc: unknown, loadYjs: () => Promise<unknown>, localOrigin?: unknown): () => void;
/**
 * The first populated room state is a baseline, not an undoable edit. The
 * origin must uniquely identify this editor's writes, including when several
 * editors share a host-owned Y.Doc.
 */
export declare function createCollaborationHistory(doc: Doc, UndoManagerClass: typeof UndoManager, localOrigin: unknown): CollaborationHistory;
//# sourceMappingURL=collaboration-history.d.ts.map