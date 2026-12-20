import { type EditorContext } from 'ooxml-core/xlsx/ui';
/**
 * Grouping (Group Selection on a date field): group a date field by seconds, minutes, hours, days,
 * months, quarters and years, from an automatic or chosen start to an automatic or chosen end.
 */
export declare function openPivotGroupDates(ctx: EditorContext): Promise<boolean | undefined>;
