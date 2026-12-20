import type { EditorCore } from './editor-core.js';
import type { TableSort, TableTextSeparator } from 'ooxml-core/docx/ui';
export declare function openTableFormula(core: EditorCore, above: boolean, submit: (value: string) => boolean): void;
export declare function openTableConvert(core: EditorCore, submit: (value: TableTextSeparator) => boolean): void;
export declare function openTableSort(core: EditorCore, width: number, column: number, headerRows: number, submit: (value: TableSort) => boolean): void;
