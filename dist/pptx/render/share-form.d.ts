/**
 * share-form: framework-free helpers for the Share dialog's start/join form
 * (field seeding, validity, and CollaborationConfig assembly). Thin sugar over
 * the neutral session builders in `share-session`, exposing the binding-facing
 * names the Share dialogs already used. Shared by every binding; each re-exports
 * these through a thin shim so the SFC/DOM layer stays presentation-only.
 */
import type { CollaborationConfig } from '../types.js';
import { buildJoinCollaborationConfig, canJoinCollaborationSession } from './share-session.js';
import type { JoinSessionFields } from './share-session.js';
/** The share form's editable fields. */
export interface ShareFormFields {
    roomId: string;
    userName: string;
    serverUrl: string;
}
/** Optional seed values for the share start form. */
export interface ShareDefaults {
    roomId?: string;
    userName?: string;
    serverUrl?: string;
}
/** Seed the form fields from the (optional) host-supplied defaults. */
export declare function seedShareFields(defaults?: ShareDefaults): ShareFormFields;
/**
 * Whether the form can start a session: room id and display name are required
 * (after trimming); the server URL may be blank, which selects the serverless
 * webrtc peer-to-peer transport.
 */
export declare function canStartShare(fields: ShareFormFields): boolean;
/** True when the current server field selects serverless peer-to-peer mode. */
export declare function isPeerToPeerShare(serverUrl: string): boolean;
/**
 * Assemble a {@link CollaborationConfig} from the (trimmed) form fields, or
 * `null` when the form is incomplete. Peers edit together under the default
 * `role: 'collaborator'`.
 */
export declare function buildShareConfig(fields: ShareFormFields): CollaborationConfig | null;
export { buildJoinCollaborationConfig as buildJoinConfig, canJoinCollaborationSession as canJoinShare, };
export type { JoinSessionFields };
//# sourceMappingURL=share-form.d.ts.map