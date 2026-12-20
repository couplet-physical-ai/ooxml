import { type ChartObject, type ChartViewModel } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
import { type ChartFillBinding } from './chart-fill-binding.js';
/** Primary series fill controls reuse the ribbon's themed color picker and core paint edits. */
export declare function createSeriesFill(ctx: EditorContext, selected: () => number, binding?: ChartFillBinding): {
    element: HTMLDivElement;
    refresh: (chart: ChartObject | undefined, model: ChartViewModel | undefined) => void;
};
