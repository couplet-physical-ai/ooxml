import type { RibbonInsertAction, RibbonInsertState } from '../render/index.js';
import type { InsertMenu } from './ribbon-insert-dom.js';
/** All Insert markup lives here. The host only reflects state and routes native intents. */
export declare function createRibbonInsertView(doc: Document, request: (intent: RibbonInsertAction) => void): {
    root: HTMLElement[];
    sync: (state: RibbonInsertState) => void;
    menus: InsertMenu[];
};
//# sourceMappingURL=ribbon-insert-view.d.ts.map