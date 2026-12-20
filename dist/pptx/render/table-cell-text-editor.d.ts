/**
 * table-cell-text-editor.ts: the rich text editor every binding mounts into a
 * table cell being edited.
 *
 * It edits the cell's text as the shape text model does (`TextSegment`s,
 * shared with shape text through `tableCellSegments`): runs keep their
 * formatting while words in them are typed over, Enter starts a paragraph,
 * Shift+Enter a line break, and Ctrl/Cmd+B, I and U format the selected text.
 * Each `input` event carries its one contiguous edit onto the runs
 * (`editSegmentsText`), so the browser owns the caret while typing and the
 * runs are never guessed back from flat text.
 *
 * Leaving the cell is reported once through `onEnd`, with the committed
 * segments (or `undefined` when nothing changed) and why: blur, a move
 * (Tab, Shift+Tab, an arrow at the text's edge), Escape, or a paste of
 * tab-separated text that fills cells. `resolveTableCellEditEnd` turns that
 * into the document update and the next cell for every binding.
 *
 * @module render/table-cell-text-editor
 */
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { TableCellCss } from './table-style.js';
import type { TableCellCaret, TableCellNavigationKey } from './table-cell-navigation.js';
/** Why the cell editor closed. */
export type TableCellEditReason = {
    reason: 'blur' | 'exit' | 'detach';
} | {
    reason: 'navigate';
    key: TableCellNavigationKey;
} | {
    reason: 'paste';
    grid: string[][];
};
/** Why the cell editor closed, with what it committed. */
export type TableCellEditEnd = {
    /** The edited segments, or `undefined` when the cell is unchanged. */
    segments: TextSegment[] | undefined;
} & TableCellEditReason;
export interface TableCellTextEditorOptions {
    /** Where the editor mounts; its content is left to the binding. */
    host: HTMLElement;
    /** The cell's content, from `tableCellSegments(cell)`. */
    segments: TextSegment[];
    /** The cell's resolved style, so runs render as they do on the slide. */
    cellCss?: TableCellCss;
    /** Where the caret starts: select everything (the default), start or end. */
    caret?: TableCellCaret;
    rtl?: boolean;
    spellCheck?: boolean;
    onEnd: (end: TableCellEditEnd) => void;
}
export interface TableCellTextEditorSession {
    /** The contenteditable surface. */
    readonly element: HTMLElement;
    /** The segments as edited so far. */
    segments(): TextSegment[];
    /** Format the selected text (the word at the caret when nothing is selected). */
    applyTextStyle(updates: Partial<TextStyle>): void;
    /** Close the editor; reports `detach` when it was still open. */
    destroy(): void;
}
/** Open the rich cell editor inside `options.host`. */
export declare function openTableCellTextEditor(options: TableCellTextEditorOptions): TableCellTextEditorSession;
//# sourceMappingURL=table-cell-text-editor.d.ts.map