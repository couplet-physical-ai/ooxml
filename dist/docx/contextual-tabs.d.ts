import type { EditorState } from 'prosemirror-state';
/** Whether the selection sits inside a table cell. */
export declare function selectionInTable(state: EditorState): boolean;
/**
 * Word shows its table tools only while a table is selected. The tab is added to the tab strip
 * when the selection enters a table and removed (falling back to Home) when it leaves.
 */
export declare function syncContextualTabs(toolbar: HTMLElement, state: EditorState): void;
