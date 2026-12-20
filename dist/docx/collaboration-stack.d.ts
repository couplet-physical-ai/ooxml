import { openCollaborationSession } from 'ooxml-core/collab';
import { CollaborationClient, refreshWordYjsPresence, WordYjsCollaboration } from 'ooxml-core/docx/ui';
import { EditorPresence } from './editor-presence.js';
import { yjsPresence } from './yjs-presence.js';
export declare const docxCollaborationStack: {
    CollaborationClient: typeof CollaborationClient;
    EditorPresence: typeof EditorPresence;
    WordYjsCollaboration: typeof WordYjsCollaboration;
    openCollaborationSession: typeof openCollaborationSession;
    refreshWordYjsPresence: typeof refreshWordYjsPresence;
    yjsPresence: typeof yjsPresence;
};
export type DocxCollaborationStack = typeof docxCollaborationStack;
