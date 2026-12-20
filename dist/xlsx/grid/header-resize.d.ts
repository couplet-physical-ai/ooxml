import type { GridView } from './grid-view.js';
/** The indices a resize applies to: every fully selected row/column when `index` is one of them. */
export declare function resizeTargets(view: GridView, axis: 'row' | 'col', index: number): number[];
/** Pixels at the current zoom to a file size (characters for columns, points for rows). */
export declare function toFileSize(view: GridView, axis: 'row' | 'col', px: number): number;
export declare function startHeaderResize(view: GridView, axis: 'row' | 'col', index: number, event: PointerEvent): void;
/** Double-click on a header border: fit the column(s) to their content, or the row(s) height. */
export declare function autoFit(view: GridView, axis: 'row' | 'col', index: number): void;
