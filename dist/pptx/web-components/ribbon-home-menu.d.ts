import type { RibbonHomeItem, RibbonHomeViewState } from '../render/index.js';
/**
 * Paint menu rows into `menu`. A row marked `checked` (or equal to `value`)
 * is exposed as a checked radio item; headings appear once per group.
 */
export declare function paintHomeMenu(doc: Document, menu: HTMLElement, items: readonly RibbonHomeItem[], state: RibbonHomeViewState, value: string | number | undefined, pick: (value: string) => void, grid?: boolean): void;
//# sourceMappingURL=ribbon-home-menu.d.ts.map