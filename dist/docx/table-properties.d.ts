import { type Table, type TableCell, type TableCellMargins } from 'ooxml-core/docx';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export type TableRowProperties = NonNullable<Table['rowProperties']>[number];
export type RowPatch = {
    [K in keyof TableRowProperties]?: TableRowProperties[K] | undefined;
};
/** Only rectangular tables currently expose formatting controls. */
export declare function textDirectionCellAvailable(state: EditorState): boolean;
/** Only rectangular tables currently expose formatting controls. */
export declare function tablePropertiesContext(state: EditorState): {
    pos: number;
    table: import("prosemirror-model").Node;
    rows: {
        pos: number;
        properties: TableRowProperties;
    }[];
    cells: {
        pos: number;
        margins: TableCellMargins;
        verticalAlign: TableCell['verticalAlign'];
    }[];
    margins: TableCellMargins;
    inheritedMargins: TableCellMargins;
} | null;
/** Patches only fields changed in the dialog; all edits form one history step. */
export declare function applyTableProperties(view: EditorView, rowPatch: RowPatch, marginPatch: TableCellMargins, 
/** Null removes all direct cell overrides; omitted leaves them untouched. */
cellMarginPatch?: TableCellMargins | null, 
/** Null removes the direct alignment override; omitted leaves it untouched. */
cellAlignment?: TableCell['verticalAlign'] | null, { alignment, indentTwips }?: Pick<Table, 'alignment' | 'indentTwips'>): boolean;
