import type { CellRange, EditSession, RemoteRange } from 'ooxml-core/xlsx';
import type { EditHistory, Selection, SelectionModel } from 'ooxml-core/xlsx/ui';
import { type CollabRuntime } from './collaboration-session.js';
import type { EditorCore } from './editor-core.js';
import { type XlsxCollaborationOptions, type XlsxCollaborationState } from './collaboration-types.js';
/** What the controller needs from the editor. */
export interface CollaborationHost {
    edit(): EditSession | undefined;
    readonly selection: SelectionModel;
    userName(): string;
    t(key: string, vars?: Record<string, string | number>): string;
    toast(message: string, kind: 'info' | 'warning' | 'error'): void;
    /** Reports a failure as `workbook-error`. */
    error(error: Error): void;
    /** Announces `collaboration-change` and refreshes the title bar. */
    changed(state: XlsxCollaborationState): void;
    /** Locks the editor while the session role is `viewer`; independent of the host's `readOnly`. */
    setRoleReadOnly(locked: boolean): void;
}
/** The part of the selection a collaborator sees: the range holding the active cell. */
export declare function presenceRange(selection: Selection): CellRange;
export declare class XlsxCollaboration {
    #private;
    private readonly host;
    private readonly load;
    constructor(host: CollaborationHost, load?: () => Promise<CollabRuntime>);
    get active(): boolean;
    /** Joined or joining. */
    get busy(): boolean;
    /** The options of the declarative `collaboration` property, if set. */
    get wanted(): XlsxCollaborationOptions | undefined;
    /**
     * Declarative sharing: while set, the open workbook is shared in that room, and a workbook
     * opened later joins it too (the room's content wins when it already has one). Undefined stops.
     */
    want(options: XlsxCollaborationOptions | undefined): void;
    /** Leaves the room before the workbook is replaced; true when it was shared. */
    suspend(): boolean;
    /**
     * Leaves the room while the editor is off the page (the session's timers would otherwise keep it
     * alive), remembering it for `resume`. A session the host passed in stays alive.
     */
    park(): void;
    /** Joins the wanted room, or the one `park` left, with the workbook now open. */
    resume(): void;
    /** Joins a room. Rejects when one is active, no workbook is open or the room is invalid. */
    start(options: XlsxCollaborationOptions): Promise<void>;
    /**
     * Leaves the room and forgets the `collaboration` property. A session the host passed in stays
     * alive; one the editor made is destroyed.
     */
    stop(): void;
    /** Restarts the connection, keeping the shared workbook and queued changes. */
    reconnect(): void;
    /** The binding's history while shared (only this window's edits), else undefined. */
    history(): EditHistory | undefined;
    remoteSelections(): readonly RemoteRange[];
    onRemoteChange(listener: () => void): () => void;
    state(): XlsxCollaborationState;
}
/** The controller of one editor, reporting through its toasts, events and render loop. */
export declare function collaborationFor(core: EditorCore): XlsxCollaboration;
