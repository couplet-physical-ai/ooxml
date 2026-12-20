import type { GridSelection } from './grid-selection.js';
import type { GridView } from './grid-view.js';
export declare function wireTooltips(view: GridView): () => void;
/** Follows the hyperlink of a cell; false when the cell has none. */
export declare function followLink(view: GridView, selection: GridSelection, row: number, col: number): boolean;
