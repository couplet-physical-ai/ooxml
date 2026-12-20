import type { Selection } from 'ooxml-core/xlsx/ui';
import type { GridView } from './grid-view.js';
/** What the active cell announces: column context, reference, value, formula, comment, range. */
export declare function describeSelection(view: GridView, selection: Selection): string;
export declare class GridA11y {
    #private;
    readonly live: HTMLDivElement;
    /** The accessible grid: a header row of column headers, then one row per sheet row. */
    readonly grid: HTMLDivElement;
    readonly input: HTMLTextAreaElement;
    constructor(view: GridView, input: HTMLTextAreaElement, editing: () => boolean);
    /** Labels the sink and announces (debounced) the new active cell after a selection change. */
    update(selection: Selection): void;
    /** Rebuilds the rows that changed after a paint, then points the sink at the active cell. */
    sync(): void;
    destroy(): void;
}
