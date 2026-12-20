import { type WordTableTools } from 'ooxml-core/docx/ui';
import type { EditorCore } from './editor-core.js';
import type { TableTabAction } from './table-ribbon.js';
export declare function runTableTabAction(core: EditorCore, action: TableTabAction, tools: WordTableTools, opener?: HTMLElement): void;
