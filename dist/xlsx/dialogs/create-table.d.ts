import { type Table } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface CreateTableProps {
    styleName?: string;
}
export declare function openCreateTable(ctx: EditorContext, props?: CreateTableProps): Promise<Table | undefined>;
