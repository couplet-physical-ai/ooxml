import type { LoadedDocument } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
/** Handed to the element's load path, which keeps what belongs to the file while one is set. */
export interface ContentReplacement {
    /** Runs once the new document is read, in the task that shows it. Throws to leave it unshown. */
    begin(session: LoadedDocument): void;
}
/** The open document as it was when the new content was handed over. */
type Opened = Pick<EditorCore, 'revision' | 'loadGeneration'>;
export declare function replaceWordContent(core: EditorCore, opened: Opened, open: (replacement: ContentReplacement) => Promise<void>): Promise<void>;
export {};
