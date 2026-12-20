import { type ChartObject } from 'ooxml-core/xlsx';
import { type ChartFillBinding } from './chart-fill-binding.js';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
/** The shared native range input pairs with the existing validated percentage field. */
export declare function createSeriesTransparency(ctx: EditorContext, selected: () => number, binding?: ChartFillBinding): {
    element: HTMLDivElement;
    refresh: (chart: ChartObject | undefined) => void;
};
