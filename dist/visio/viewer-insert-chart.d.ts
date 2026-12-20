import type { OfficeChartPreview, OfficeChartValue } from '../dialog/chart-picker.js';
type Dialog = HTMLElement & {
    open: boolean;
    show(): void;
    close(): void;
};
type Picker = HTMLElement & {
    types: {
        id: string;
        label: string;
    }[];
    groupings: {
        id: string;
        label: string;
    }[];
    groupedTypes: string[];
    drawPreview: OfficeChartPreview;
    value: OfficeChartValue;
};
/** What the dialog hands back: the workbook to embed and its metafile preview. */
export interface ChartObjectData {
    workbook: Uint8Array;
    preview: Uint8Array;
}
/** The chart object being edited; absent for a new chart. */
export interface ChartTarget {
    pageId: string;
    shapeId: string;
    /** The shape's size in inches, so the preview keeps its proportions. */
    width: number;
    height: number;
    generation: number;
}
/** Draws an SVG document to pixels; replaceable for tests (a metafile preview needs raw pixels). */
export type RasterizeSvg = (doc: Document, svg: string, width: number, height: number) => Promise<{
    width: number;
    height: number;
    rgba: Uint8ClampedArray;
}>;
/** The browser's canvas draws the SVG; a chart is never loaded from a URL, only from this blob. */
export declare const rasterizeSvg: RasterizeSvg;
/**
 * Insert > Chart and Edit Chart: the shared chart picker (type, grouping, title and a data grid
 * with a live preview) in a dialog. OK writes an Excel workbook holding the chart, draws the same
 * chart as a metafile preview and hands both to `submit`, which embeds them as an object. The
 * chart is a real embedded workbook, so Visio itself can open it in Excel.
 */
export declare class InsertChartDialog {
    #private;
    readonly dialog: Dialog;
    readonly picker: Picker;
    readonly error: HTMLElement;
    constructor(root: ShadowRoot, submit: (data: ChartObjectData, target: ChartTarget | undefined) => Promise<void>, rasterize?: RasterizeSvg);
    /** Open for a new chart, with sample data ready to be replaced. */
    open(): void;
    /** Open an existing chart object with its own type, title and data. False if it has no chart. */
    edit(target: ChartTarget, workbook: Uint8Array): Promise<boolean>;
    close(): void;
    /** The chart being edited while the dialog is open, so a host can close it if the shape goes. */
    get target(): ChartTarget | undefined;
}
export {};
