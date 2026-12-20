import { type WordDesignScheme } from 'ooxml-core/docx';
import type { EditorCore } from './editor-core.js';
export declare function readDesignSchemes(core: EditorCore): WordDesignScheme[];
export declare function changeDesignScheme(core: EditorCore, previous: WordDesignScheme | undefined, next: WordDesignScheme | undefined): boolean;
