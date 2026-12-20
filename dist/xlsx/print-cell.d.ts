import { type CellView } from 'ooxml-core/xlsx';
export declare const escapeHtml: (text: string) => string;
/** Inline CSS for one cell view. */
export declare function cellCss(view: CellView): string;
