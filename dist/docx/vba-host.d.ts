import type { EditorCore } from './editor-core.js';
export declare function documentVbaHost(core: EditorCore, signal?: AbortSignal, dialect?: 'word' | 'writer'): import("ooxml-core/vba/run").VbaOfficeHost;
