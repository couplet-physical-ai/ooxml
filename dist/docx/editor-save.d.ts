import { type DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
/** Saves a projection with the template's original package and any pictures staged in the editor. */
export declare function saveEditorModel(core: EditorCore, projection: DocumentModel, output?: 'source' | 'merged' | 'document' | 'template' | 'doc'): Promise<Uint8Array>;
