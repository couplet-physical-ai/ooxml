import { type PivotCondition, type PivotTable } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The choices in Excel's order: none, the comparisons, the relative periods, the calendar. */
export declare const DATE_FILTER_CHOICES: readonly (readonly [string, string])[];
export interface DateFilterSection {
    /** The rows the dialog shows under the field choice. */
    nodes: HTMLElement[];
    /** Shows the section for an axis field (hidden when it has no dates) with its filter. */
    show(field: string): void;
    /** The patch target and the filter to set, or undefined when the field takes no date filter. */
    read(): {
        field: string;
        condition: PivotCondition | null;
    } | undefined;
}
/** The Date Filters rows of the Filter PivotTable Field dialog. */
export declare function dateFilterSection(ctx: EditorContext, pivot: PivotTable): DateFilterSection;
