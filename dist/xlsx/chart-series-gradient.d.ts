import { type ChartObject, type ChartViewModel } from 'ooxml-core/xlsx';
import { type ChartFillBinding } from './chart-fill-binding.js';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function createSeriesGradient(ctx: EditorContext, selected: () => number, binding?: ChartFillBinding): {
    element: HTMLDivElement;
    refresh: (chart: ChartObject | undefined, view: ChartViewModel | undefined) => void;
    create: () => void;
};
