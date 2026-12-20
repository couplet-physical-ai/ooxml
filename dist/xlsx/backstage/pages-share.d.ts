/**
 * File > Share: whether this workbook is shared, who is in the session, and the "Share with people"
 * button that opens the Share dialog every product uses (`office-ui-share-dialog`), where the user
 * starts, joins or stops a session and copies its invitation link. Visio's page is the same.
 */
import { type PresenceParticipant } from '../../presence.js';
import type { XlsxCollaborationState } from '../collaboration-types.js';
import { type PageContext } from './parts.js';
/** What the Share page needs from the editor. */
export interface ShareHost {
    state(): XlsxCollaborationState;
    /** Share with people: the Share command (a host may take it over), else the Share dialog. */
    open(): void;
    stop(): void;
}
export declare function renderShare(page: PageContext): void;
/** The people in the room as the shared presence stack lists them. */
export declare function participants(state: XlsxCollaborationState): PresenceParticipant[];
