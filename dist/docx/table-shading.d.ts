import type { EditorState, Transaction } from 'prosemirror-state';
import type { ThemeColorReference } from 'ooxml-core/docx';
import type { TableBorderContext } from './table-border-commands.js';
/** Undefined means mixed fills; null means no visible fill. */
export declare function readCellFill(ctx: TableBorderContext, state: EditorState, scope: 'cell' | 'table'): string | null | undefined;
/** Adds shading to the border transaction, so applying the dialog is one undo step. */
export declare function applyCellFill(tr: Transaction, ctx: TableBorderContext, scope: 'cell' | 'table', fill: string | null, theme?: ThemeColorReference): void;
