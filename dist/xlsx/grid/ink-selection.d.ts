import type { InkCoordinate } from 'ooxml-core/drawingml';
import type { InkObject } from 'ooxml-core/xlsx';
import type { GridView } from './grid-view.js';
interface Held {
    index: number;
    ink: InkObject;
    /** The strokes it framed: an edit of the drawing replaces them. */
    strokes: InkObject['strokes'];
    indexes: number[];
}
export declare class InkSelection {
    #private;
    constructor(view: GridView);
    /** Holds the strokes inside `polygon` (sheet points at 100%) and frames them. */
    select(polygon: InkCoordinate[]): void;
    /** The held strokes, or all strokes of the selected ink drawing; drops a stale selection. */
    held(): Held[];
    get size(): number;
    clear(): void;
    /** Removes the held strokes from their drawings, each box fitted to what it keeps. */
    remove(selection: readonly Held[]): void;
    /** Ink to Shape, one undo step: each recognised selection becomes a shape outlined in its colour. */
    inkToShape(): boolean;
}
export {};
