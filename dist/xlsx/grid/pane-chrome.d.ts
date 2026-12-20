import type { GridMetrics, VisibleCells } from 'ooxml-core/xlsx';
import type { Selection } from 'ooxml-core/xlsx/ui';
import type { GridGeometry } from 'ooxml-core/xlsx/ui';
import type { HeaderLayer } from './headers.js';
/** Thickness of a split bar in pixels. */
export declare const SPLIT_BAR = 5;
export interface HeaderPane {
    box: HTMLDivElement;
    layer: HeaderLayer;
}
export interface ChromeNodes {
    colHeaders: {
        frozen: HeaderPane;
        scroll: HeaderPane;
    };
    rowHeaders: {
        frozen: HeaderPane;
        scroll: HeaderPane;
    };
    corner: HTMLDivElement;
    freezeH: HTMLDivElement;
    freezeV: HTMLDivElement;
}
export declare function paintChrome(nodes: ChromeNodes, g: GridGeometry, metrics: GridMetrics, vis: VisibleCells, selection: Selection, layoutChanged: boolean, headersChanged: boolean, numericColumns: boolean): void;
