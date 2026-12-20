import type { GridInk } from 'ooxml-core/xlsx/ui';
import type { GridView } from './grid-view.js';
export interface GridInkWiring {
    ink: GridInk;
    /** For the grid's pointer handling: whether a press on the cells is ink (never a selection). */
    inking(event: PointerEvent): boolean;
    destroy(): void;
}
export declare function wireGridInk(view: GridView): GridInkWiring;
