import type { DocumentModel, ThemeColorReference } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
export declare function applyFont(view: EditorView, key: 'family' | 'size' | 'color', value: string): void;
/**
 * Font Color: a Theme Colors pick stores its theme reference with the colour (`w:themeColor`,
 * tint or shade, and the colour as `w:val`); any other colour replaces a theme reference.
 */
export declare function applyFontColor(view: EditorView, value: string, theme?: ThemeColorReference): void;
/** Underline Color, as Font Color: `'automatic'` follows the text colour. */
export declare function applyUnderlineColor(view: EditorView, value: string, theme?: ThemeColorReference): void;
export declare function clearFormatting(view: EditorView): void;
export declare const MAX_TABLE_ROWS = 100;
export declare const MAX_TABLE_COLUMNS = 20;
/** Inserts a table of `size` (2 x 2 when unspecified, at most 100 rows and 20 columns). */
export declare function insertTable(view: EditorView, idGenerator?: (kind: string) => string, size?: {
    rows?: number;
    columns?: number;
}): void;
export declare function updateParagraphs(view: EditorView, key: 'indent' | 'spacingBefore' | 'spacingAfter' | 'lineSpacing', value: string): void;
export declare function applyPageStyles(paper: HTMLElement, model: DocumentModel, zoom: number): void;
