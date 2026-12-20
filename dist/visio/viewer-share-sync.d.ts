import type { CollabSession } from 'ooxml-core/collab';
import type { DrawingEditor } from 'ooxml-core/visio/collab';
import type { ViewerController } from './controller.js';
export type Collab = typeof import('ooxml-core/collab');
export type DrawingCollab = typeof import('ooxml-core/visio/collab');
export type Session = ReturnType<Collab['createCollabSession']>;
export interface DrawingSyncOptions {
    /** `join` never seeds an empty room with the drawing this window already has open. */
    join: boolean;
    /** Reports a failure to share or apply a change. */
    fail(message: string): void;
}
/** The DOM-free editor the shared-drawing binding drives, over a viewer controller. */
export declare function controllerEditor(controller: ViewerController): DrawingEditor;
/**
 * Property-level sync of one drawing over a shared session (`ooxml-core/visio/collab`): pages,
 * shapes (per cell, row and section), connectors, masters and media merge per item; styles, theme
 * and document settings are shared whole. Undo and redo act on this
 * window's own edits. It borrows the session; the caller owns its lifetime.
 */
export declare class DrawingSync {
    #private;
    private readonly controller;
    constructor(drawing: DrawingCollab, session: Pick<CollabSession<object>, 'doc' | 'synced' | 'canWrite' | 'on'>, controller: ViewerController, options: DrawingSyncOptions);
    /** Resolves when queued publishing and applying has finished. */
    idle(): Promise<void>;
    dispose(): void;
}
