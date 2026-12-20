import type { Node, ResolvedPos } from 'prosemirror-model';
import { Selection, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export declare function dispatchTableEdit(view: EditorView, transaction: Transaction): void;
/** Insertion keeps the same textblock and offset when the table is replaced. */
export declare function tableCaret(tr: Transaction, table: Node, tablePos: number, caret: ResolvedPos): Selection;
