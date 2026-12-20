import type { CellItem } from 'ooxml-core/xlsx/ui';
export declare class CellLayer {
    #private;
    readonly element: HTMLDivElement;
    constructor(doc: Document);
    get size(): number;
    /** Paints `items`; nodes not in the list go back to the pool. */
    render(items: readonly CellItem[], zoom: number): void;
    nodeAt(row: number, col: number): HTMLElement | undefined;
    clear(): void;
}
/** Writes a cell node from scratch (only called when its signature changed). */
export declare function paintCell(doc: Document, node: HTMLElement, item: CellItem, zoom: number): void;
