import type { EditorView } from 'prosemirror-view';
export type SortOrder = 'ascending' | 'descending';
/**
 * Home > Sort: orders the selected paragraphs by their text, using the display language's
 * collation with numbers compared as numbers ("Item 2" before "Item 10"). Only top-level
 * paragraphs sort; a selection that includes a table is refused rather than partly sorted.
 * Returns whether anything moved.
 */
export declare function sortParagraphs(view: EditorView, order: SortOrder, locale?: string): boolean;
