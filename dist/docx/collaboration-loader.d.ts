import type { DocxCollaborationStack } from './collaboration-stack.js';
/** Makes the stack available without loading it (`ooxml-ui/docx` does this when it loads). */
export declare function provideDocxCollaborationStack(stack: DocxCollaborationStack): void;
/** Whether the stack is available, so a collaboration can start synchronously. */
export declare function docxCollaborationReady(): boolean;
/** The stack, for code that runs only once a collaboration started (or is starting). */
export declare function docxCollaborationStack(): DocxCollaborationStack;
/**
 * Loads Word's collaboration code (Yjs, the ProseMirror bindings and `ooxml-core/collab`) so that
 * `startCollaboration` and `startYjsCollaboration` can run. Needed only with
 * `ooxml-ui/docx/editor`, which leaves that code out until a document is shared; `ooxml-ui/docx`
 * has it loaded already, and the `collaboration` property loads it by itself. Resolves at once
 * when it is loaded; a failed download rejects, and a later call tries again.
 */
export declare function prepareDocxCollaboration(): Promise<void>;
