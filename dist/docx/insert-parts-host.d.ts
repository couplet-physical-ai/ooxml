import type { EditorCore } from './editor-core.js';
import type { InsertPartsHost } from './insert-parts-dialogs.js';
/**
 * What the Quick Parts, Signature Line and Online Video dialogs use of the editor. Building blocks
 * live on the model (`glossary`) and are written to the glossary part on save; a document being
 * edited by several people does not take glossary changes, since that part is not shared.
 */
export declare function createInsertPartsHost(core: EditorCore): InsertPartsHost;
