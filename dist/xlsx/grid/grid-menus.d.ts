import type { GridView } from './grid-view.js';
export type MenuKind = 'cell' | 'row' | 'col';
/** Which menu the current selection calls for (whole rows / columns get the header menus). */
export declare function menuKindFor(view: GridView): MenuKind;
export declare function openGridMenu(view: GridView, kind: MenuKind, x: number, y: number, refocus: () => void): void;
/** Opens the menu for the active cell's position (keyboard). */
export declare function openMenuAtActive(view: GridView, refocus: () => void): void;
export declare function wireMenus(view: GridView, refocus: () => void): () => void;
