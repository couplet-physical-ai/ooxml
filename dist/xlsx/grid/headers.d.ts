import { type GridMetrics } from 'ooxml-core/xlsx';
export type HeaderAxis = 'row' | 'col';
export type HeaderState = 'none' | 'part' | 'full';
export declare class HeaderLayer {
    #private;
    readonly element: HTMLDivElement;
    constructor(doc: Document, axis: HeaderAxis);
    render(metrics: GridMetrics, indices: readonly number[], state: (index: number) => HeaderState, fontPx: number, numericColumns?: boolean): void;
}
