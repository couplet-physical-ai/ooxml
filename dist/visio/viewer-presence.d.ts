import type { VisioPresence } from 'ooxml-core/visio/ui';
import type { CollabSession } from 'ooxml-core/collab';
import type { ViewerController } from './controller.js';
import { type PeerPresence } from './viewer-presence-overlay.js';
/**
 * Live cursors and selections of one shared drawing: publishes this window's page, pointer and
 * selection through the session's presence (already throttled there) and draws the peers that
 * are on the same page over the canvas. It borrows the session; the caller owns its lifetime.
 */
export declare class ViewerPresence {
    #private;
    private readonly session;
    private readonly controller;
    private readonly viewport;
    constructor(session: CollabSession<VisioPresence>, controller: ViewerController, viewport: HTMLElement | null);
    /** The remote collaborators currently drawn (same page or not). */
    get peers(): readonly PeerPresence[];
    dispose(): void;
}
