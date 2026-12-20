/**
 * table-cell-text-editor-dom.ts: the DOM half of the table cell text editor.
 * Renders a cell's rich segments into a contenteditable root (one block per
 * paragraph, one span per run, `<br data-cell-line-break>` for a soft break)
 * and reads text and caret offsets back in the same coordinates the segments
 * use: a paragraph or line break is one `\n`.
 *
 * Browser edits may add or drop wrappers; the reader only trusts text nodes,
 * marked line breaks and block boundaries, so a stray placeholder `<br>` or an
 * extra inline wrapper never changes the text.
 *
 * @module render/table-cell-text-editor-dom
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
/** The editor's text, breaks as `\n`. */
export declare function readCellEditorText(root: HTMLElement): string;
/** The text offset of a DOM position inside the editor. */
export declare function cellEditorOffsetOf(root: HTMLElement, node: Node, offset: number): number;
/** The current selection as text offsets, or `undefined` when it is outside the editor. */
export declare function readCellEditorSelection(root: HTMLElement): {
    start: number;
    end: number;
} | undefined;
/** Select text offsets `[start, end]` in the editor. */
export declare function setCellEditorSelection(root: HTMLElement, start: number, end?: number): void;
/** Render `segments` into `root`, replacing its content. */
export declare function renderCellEditorSegments(root: HTMLElement, segments: readonly TextSegment[], cellCss?: TableCellCss): void;
/**
 * Where the caret sits for the arrow-key boundaries: at the start or end of
 * the text, and on its first or last visual line. Lines come from layout
 * rectangles; without layout (no rectangles) the first and last paragraphs
 * stand in for them.
 */
export declare function readCellEditorCaret(root: HTMLElement): {
    collapsed: boolean;
    atStart: boolean;
    atEnd: boolean;
    onFirstLine: boolean;
    onLastLine: boolean;
};
//# sourceMappingURL=table-cell-text-editor-dom.d.ts.map