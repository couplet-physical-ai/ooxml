import { type CollabSession } from 'ooxml-core/collab/light';
import type { WordYjsOptions } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core.js';
import { type DocxCollaborationOptions, type DocxCollaborationState } from './collaboration-types.js';
/** What the controller needs from the editor. */
export interface RoomHost {
    /** The editor is mounted with a view the document can be bound to. */
    ready(): boolean;
    /** A document is being loaded; joining waits for it. */
    loading(): boolean;
    author(): string;
    join(session: CollabSession, options: WordYjsOptions): void;
    leave(): void;
    error(error: Error): void;
    changed(state: DocxCollaborationState): void;
}
export declare class DocxRoom {
    #private;
    private readonly host;
    constructor(host: RoomHost);
    /** The options of the declarative `collaboration` property, if set. */
    get wanted(): DocxCollaborationOptions | undefined;
    /** Joined or joining through the property. */
    get busy(): boolean;
    /** The session of a join still waiting to bind, for `reconnectCollaboration`. */
    get pendingSession(): CollabSession | undefined;
    /** Declarative sharing: while set, the open document is shared; undefined leaves. */
    want(options: DocxCollaborationOptions | undefined): void;
    /** Forgets the property and leaves. True when there was anything to leave. */
    stop(): boolean;
    /** Leaves before the document is replaced; true when it was shared through the property. */
    suspend(): boolean;
    /** Joins the wanted room with the document now open. */
    resume(): void;
    /** The Yjs binding started or stopped (through the property or `startYjsCollaboration`). */
    yjsChanged(session: CollabSession | undefined): void;
    state(): DocxCollaborationState;
    /** Leaves the room; a session the host passed in stays alive, one made here is destroyed. */
    leave(): void;
}
/** Binds the open document to a synchronized session (the body of `startYjsCollaboration`). */
export declare function joinYjs(core: EditorCore, session: CollabSession, options: WordYjsOptions): void;
/** Detaches the Yjs binding, keeping its current content, comments and new picture parts. */
export declare function leaveYjs(core: EditorCore): void;
/** The controller of one editor, reporting through its events and error channel. */
export declare function roomFor(core: EditorCore): DocxRoom;
