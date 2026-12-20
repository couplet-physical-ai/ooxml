import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type SeriesType = 'linear' | 'growth' | 'date';
export type DateUnit = 'day' | 'weekday' | 'month' | 'year';
/** `count` values starting at `start`; stops before passing `stop`. */
export declare function seriesValues(start: number, count: number, type: SeriesType, step: number, options?: {
    stop?: number;
    unit?: DateUnit;
    date1904?: boolean;
}): number[];
export declare function openFillSeries(ctx: EditorContext): Promise<number | undefined>;
