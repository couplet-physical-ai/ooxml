/** The gap (0..n) nearest to `clientX`: before the first tab whose midpoint lies right of it. */
export declare function slotAt(tabs: HTMLElement[], clientX: number): number;
/** The index a tab at `from` ends up at when dropped into gap `slot` of the same list. */
export declare function indexAfterDrop(from: number, slot: number): number;
export interface TabDragHost {
    /** Receives the pointer events and the pointer capture. */
    area: HTMLElement;
    /** The tab elements in display order. */
    tabs(): HTMLElement[];
    /** Whether this pointer-down target may start a drag. */
    canDrag(tab: HTMLElement): boolean;
    /** Class names for the dragged tab and the insertion marker. */
    draggingClass: string;
    markerClass: string;
    /** Where the marker is appended, and the element its `left` is measured from. */
    markerParent: ParentNode;
    markerBox: HTMLElement;
    /** Selector matching a tab element. */
    tabSelector: string;
    /** Inclusive gap range the tab may be dropped into; defaults to every gap. */
    limit?(tab: HTMLElement): [number, number];
    /** Called once with the tab and the chosen gap when a drag completes. */
    drop(tab: HTMLElement, slot: number): void;
}
/** Wires pointer dragging on `host.area`; returns a disposer. */
export declare function wireTabDrag(host: TabDragHost): () => void;
