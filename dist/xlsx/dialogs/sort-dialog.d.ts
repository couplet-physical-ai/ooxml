import { type SortKey } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type SortKeySpec = SortKey & {
    descending: boolean;
};
export declare function sortDialog(ctx: EditorContext): Promise<SortKeySpec[] | undefined>;
