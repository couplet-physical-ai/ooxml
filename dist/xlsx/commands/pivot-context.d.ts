import { type PivotTable, type PivotTablePatch } from 'ooxml-core/xlsx';
import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
export declare const pivotConnection: (ctx: EditorContext) => boolean;
export declare const pivotEdit: (command: Omit<Command, 'editing' | 'unavailable'> & {
    unavailable?: string;
}) => Command;
export declare function patchCommand(id: string, label: string, patch: (pivot: PivotTable) => Omit<PivotTablePatch, 'source'>, options?: Pick<Command, 'checked' | 'enabled'> & {
    unavailable?: string;
}): Command;
export declare const multiRows: (ctx: EditorContext) => boolean;
export declare function pivotAnalyzeCommands(): Command[];
