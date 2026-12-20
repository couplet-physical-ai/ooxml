import type { CollabSession } from 'ooxml-core/collab';
import type { XlsxPresence } from 'ooxml-core/xlsx/collab';
import type { XlsxCollaborationOptions } from './collaboration-types.js';
/** The two runtime modules sharing needs; loaded only when sharing starts. */
export type CollabRuntime = [
    typeof import('ooxml-core/collab'),
    typeof import('ooxml-core/xlsx/collab')
];
export declare function createRoomSession(collab: CollabRuntime[0], xlsx: CollabRuntime[1], options: XlsxCollaborationOptions, defaultName: string): CollabSession<XlsxPresence>;
