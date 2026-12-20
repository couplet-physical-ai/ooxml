export interface PrintDragScroll {
    update(x: number, y: number): void;
    stop(): void;
    destroy(): void;
}
/** Scroll only the document viewport; each tick extends the original editor selection. */
export declare function createPrintDragScroll(viewport: HTMLElement, selectAt: (x: number, y: number) => void): PrintDragScroll;
