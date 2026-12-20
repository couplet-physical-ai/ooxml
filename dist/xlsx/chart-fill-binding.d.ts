import { type ChartObject, type ChartViewModel, type ChartPatch, type Color, type ChartGradientEdit, type ChartFillPart } from 'ooxml-core/xlsx';
import type { DrawingFill } from 'ooxml-core/drawingml';
import type { ChartGradientFill } from 'ooxml-core/chart';
/** UI target binding; every model edit and temporary model remains in core. */
export interface ChartFillBinding {
    commandId: string;
    key(): number | ChartFillPart;
    fill(chart: ChartObject): DrawingFill | undefined;
    gradient(view: ChartViewModel): ChartGradientFill | undefined;
    paint(view: ChartViewModel): string | undefined;
    rectangular(chart: ChartObject): boolean;
    color(chart: ChartObject, color: Color | null): ChartPatch | undefined;
    solid(chart: ChartObject): ChartPatch | undefined;
    edit(chart: ChartObject, edit: ChartGradientEdit): {
        patch: ChartPatch;
        stopIndex: number;
    } | undefined;
    transparency(chart: ChartObject): number | undefined;
    setTransparency(chart: ChartObject, value: number): ChartPatch | undefined;
    preview(chart: ChartObject, patch: ChartPatch): ChartObject;
}
export declare function seriesFillBinding(selected: () => number): ChartFillBinding;
export declare function backgroundFillBinding(selected: () => ChartFillPart): ChartFillBinding;
