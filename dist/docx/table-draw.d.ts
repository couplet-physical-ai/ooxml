import type { EditorCore } from './editor-core.js';
import { type BorderPen } from './table-border-commands.js';
import type { TableTabAction } from './table-ribbon.js';
type Mode = Extract<TableTabAction, {
    key: 'draw';
}>['value'];
export declare function toggleTableDraw(core: EditorCore, mode: Mode, pen: BorderPen): void;
export {};
