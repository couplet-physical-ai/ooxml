export type { RibbonAction } from './ribbon-action.js';
export declare function createRibbon(locale?: string): HTMLElement;
/** Gives every select the tooltip of its selected label so an ellipsized value stays readable. */
export declare function syncSelectTitles(root: ParentNode): void;
export declare function mountInsertPartsRibbon(root: HTMLElement): Promise<void>;
export declare function setRibbonLocale(root: HTMLElement, value: string): void;
/** Load contextual commands after the selection first enters a table. */
export declare function loadTablePanels(root: HTMLElement): Promise<typeof import("./table-ribbon-state.js").syncTableControls>;
