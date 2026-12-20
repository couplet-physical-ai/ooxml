import { type DocxRevealTarget } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core.js';
/** `reveal()`: Print Layout scrolls to the target and highlights it; other views scroll to it. */
export declare function revealTarget(core: EditorCore, target: DocxRevealTarget): boolean;
