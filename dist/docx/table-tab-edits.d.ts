import type { DocumentModel, Table, TableStyleCatalog } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
import { type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { tableTabContext } from './table-tab-context.js';
import type { TableTabAction } from './table-ribbon.js';
export type TableContext = NonNullable<ReturnType<typeof tableTabContext>>;
export declare function currentTable(model: DocumentModel, context: TableContext): Table | undefined;
/** Applies only document attributes that changed. Keep the caret and all inline nodes intact. */
export declare function patchTableNode(tr: Transaction, pos: number, node: Node, table: Table, styles?: TableStyleCatalog, theme?: DocumentModel['theme']): Transaction;
export declare function selectTableParts(view: EditorView, context: TableContext, kind: Extract<TableTabAction, {
    key: 'select';
}>['value']): void;
export declare function alignTableCells(view: EditorView, context: TableContext, action: Extract<TableTabAction, {
    key: 'align';
}>): void;
export declare function replaceTableWithText(view: EditorView, context: TableContext, paragraphs: Table['rows'][number][number]['paragraphs']): void;
export declare function reorderTableRows(view: EditorView, context: TableContext, original: Table, sorted: Table): void;
