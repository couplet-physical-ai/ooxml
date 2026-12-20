import type { Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import type { EditorCore } from './editor-core.js';
import type { TableTabAction } from './table-ribbon.js';
export declare function tableTabContext(state: EditorState): {
    node: Node;
    pos: number;
    top: number;
    bottom: number;
    firstColumn: number;
    lastColumn: number;
    plain: boolean;
} | undefined;
type Context = NonNullable<ReturnType<typeof tableTabContext>>;
export declare function canRepeatAt(context: Context): boolean;
export declare function tableTabReason(core: EditorCore, key: TableTabAction['key'], context?: Context): "tableTab.editable" | "tableTab.headerStart" | "tableTab.rectangular" | "tableTab.selectCell" | "tableTab.tracking" | undefined;
/**
 * Why Draw Table and the Eraser cannot edit now. Unlike the other table commands they also work on
 * merged tables (through the merge-aware structure path), and Draw Table also outside a table.
 */
export declare function freeformTableReason(core: EditorCore): "tableTab.editable" | "tableTab.tracking" | undefined;
export declare function syncTableTab(core: EditorCore, measure?: boolean): void;
export declare function tableCells(node: Node, tablePos: number): {
    row: number;
    column: number;
    node: Node;
    pos: number;
}[];
export {};
