import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
/** The editor's document model, brought up to date with a collaboration session's shared state. */
export declare function currentModel(core: EditorCore): DocumentModel;
