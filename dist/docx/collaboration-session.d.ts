import type { EditorView } from 'prosemirror-view';
import type { CollaborationClient, CollaborationConfig, StepBatch, WordYjsCollaboration, WordYjsOptions } from 'ooxml-core/docx/ui';
import type { EditorPresence } from './editor-presence.js';
import type { CollabSession } from 'ooxml-core/collab/light';
import type { Node } from 'prosemirror-model';
/**
 * One editor's collaboration state: step client, presence and collaborative id generator. Their
 * classes come from the collaboration stack (`collaboration-loader.ts`), loaded before a start.
 */
export declare class CollaborationSession {
    private readonly element;
    private readonly getView;
    client?: CollaborationClient | undefined;
    yjs?: WordYjsCollaboration | undefined;
    presence?: EditorPresence | undefined;
    ids?: ((kind: string) => string) | undefined;
    /** Called after a Yjs binding starts (with its session) or stops (undefined). */
    onYjsChange?: ((session: CollabSession | undefined) => void) | undefined;
    private sendScheduled;
    constructor(element: HTMLElement, getView: () => EditorView | undefined);
    get active(): boolean;
    start(config: CollaborationConfig): void;
    startYjs(session: CollabSession, doc: Node, options: WordYjsOptions): void;
    stop(): void;
    /** Coalesces pending steps into one `collaboration-send` event per microtask. */
    scheduleSend(pending: () => StepBatch | null): void;
}
