import type { CollaborationState } from 'ooxml-core/collab';
import type { OfficeProfile } from '../controls.js';
import type { ViewerController } from './controller.js';
import { type Collab, type DrawingCollab } from './viewer-share-sync.js';
import type { VisioCollaborationOptions } from './collaboration-types.js';
/** Not sharing: what `collaborationState` reports before a join and after a leave. */
export declare const NOT_SHARING: CollaborationState;
/**
 * Sharing of one `<visio-viewer>` over `ooxml-core/collab` (Yjs): the File > Share panel and the
 * host's `collaboration` property drive the same session. Peers merge pages, shapes and
 * connectors item by item (see `DrawingSync`). The collab runtime loads only when sharing starts.
 */
export declare class ViewerShare {
    #private;
    private readonly controller;
    private readonly profile;
    private readonly loadCollab;
    private readonly loadDrawing;
    /** Called whenever `state` may have changed. */
    onChange: (state: CollaborationState) => void;
    /** Called with the failure of a declarative join. */
    onError: (error: Error) => void;
    /** File > Share > Share with people: the element opens the Share dialog. */
    onOpen: () => void;
    /** The display language, for the reason sharing stopped. */
    locale: () => string;
    constructor(root: ShadowRoot, controller: ViewerController, profile: () => OfficeProfile, loadCollab?: () => Promise<Collab>, loadDrawing?: () => Promise<DrawingCollab>);
    get active(): boolean;
    /** The options of the declarative `collaboration` property, if set. */
    get wanted(): VisioCollaborationOptions | null;
    get state(): CollaborationState;
    /** Declarative sharing: while set, the drawing is shared; null leaves the room. */
    want(options: VisioCollaborationOptions | null): void;
    /** Leaves the room and forgets the `collaboration` property. */
    stop(): void;
    reconnect(): void;
    wire(): () => void;
    /**
     * The Share dialog's Start or Join. Rejects (and says why on File > Share) when a session is
     * already open or the room cannot be opened.
     */
    start(options: VisioCollaborationOptions): Promise<void>;
}
