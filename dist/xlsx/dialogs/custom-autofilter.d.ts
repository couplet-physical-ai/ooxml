import { type CustomOperator, type FilterColumnKind } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface CustomAutoFilterProps {
    /** Zero-based sheet column of the filter column. */
    col?: number;
    kind?: FilterColumnKind;
    /** Operator preselected in the first row (a drop-down preset). */
    operator?: CustomOperator;
    /** Between: the two rows are "is greater than or equal to" and "is less than or equal to". */
    between?: boolean;
}
export declare function openCustomAutoFilter(ctx: EditorContext, props: CustomAutoFilterProps): Promise<boolean | undefined>;
