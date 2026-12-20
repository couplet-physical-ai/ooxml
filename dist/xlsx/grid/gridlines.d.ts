import type { GridMetrics } from 'ooxml-core/xlsx';
export declare class GridlineLayer {
    #private;
    readonly element: HTMLDivElement;
    constructor(doc: Document);
    render(metrics: GridMetrics, rows: readonly number[], cols: readonly number[], visible: boolean): void;
}
