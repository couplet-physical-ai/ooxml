export { slotAt } from '../../chrome/tab-drag.js';
/** The sheet index a sheet dropped before visible slot `slot` ends up at (`moveSheet` target). */
export declare function dropTarget(visible: number[], from: number, slot: number): number;
export interface DragHost {
    strip: HTMLElement;
    enabled(): boolean;
    visible(): number[];
    move(from: number, to: number): void;
}
/** Wires pointer dragging on the strip; returns a disposer. */
export declare function wireTabDrag(host: DragHost): () => void;
