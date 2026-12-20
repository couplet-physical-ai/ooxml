import type { PptxSlide } from 'ooxml-core/pptx';
import type { CollaborationRole, CollaborationSessionIntent } from '../types.js';
import type { ExternalCollaborationSession } from './collaboration-external-session.js';
import type { CollaborationLivePatcher } from './collaboration-live-patch.js';
import type { CollabLoadOrigin } from './collaboration-load-origin.js';
import type { ConnectionStatus } from './collaboration-presence.js';
import type { YjsFactories } from './collaboration-sync.js';
import type { SyncGate } from './collaboration-sync-gate.js';
export interface ExternalCollaborationReadinessOptions {
    gate: Pick<SyncGate, 'isOpen' | 'open' | 'reset'>;
    livePatcher?: CollaborationLivePatcher;
    factories: YjsFactories;
    role?: CollaborationRole;
    sessionIntent?: CollaborationSessionIntent;
    onStatus: (status: ConnectionStatus) => void;
    /** Apply the authoritative slides and update the binding's echo baseline. */
    adoptSlides: (slides: PptxSlide[]) => void;
    /**
     * The adopted room slides replaced the deck the user had open (a join, or a room that
     * replaced a bootstrap load): the binding reports it as a presentation load.
     */
    onRoomReplacedDeck?: () => void;
    /** Publish the latest local deck; discard a startup echo baseline when seeding. */
    onReady?: (state: {
        seedEmptyRoom: boolean;
    }) => void;
    /** Revoke pending asynchronous writes before the host can become ready again. */
    onSuspend?: () => void;
    onReadOnlyChange?: (readOnly: boolean) => void;
}
export interface ExternalCollaborationReadiness {
    /** Remove only viewer listeners, without destroying host resources. */
    (): void;
    /** Re-evaluate after a local load or a binding's initial setup. */
    refresh: () => void;
    /** Explicit File > Open may initialize an empty join room. */
    allowLocalLoad: () => void;
    /** Returns true when an authoritative room replaced a bootstrap load. */
    handleLoad: (origin: CollabLoadOrigin) => boolean;
    canWrite: () => boolean;
}
/** One readiness/adoption policy for both full-deck and interim writes. */
export declare function observeExternalCollaborationReadiness(session: ExternalCollaborationSession, options: ExternalCollaborationReadinessOptions): ExternalCollaborationReadiness;
//# sourceMappingURL=collaboration-external-readiness.d.ts.map