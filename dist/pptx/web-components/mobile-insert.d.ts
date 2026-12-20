import type { RibbonInsertIntent, RibbonInsertState } from '../render/index.js';
export type MobileInsertRequestEvent = CustomEvent<RibbonInsertIntent>;
export interface PptxUiMobileInsertElement extends HTMLElement {
    state: RibbonInsertState;
    /** Back to the tile grid, e.g. when the host reopens the sheet. */
    reset(): void;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-mobile-insert': PptxUiMobileInsertElement;
    }
}
/**
 * The phone Insert sheet draws its tiles and menus from the same shared Insert
 * definitions as `pptx-ui-ribbon-insert` (labels, icons, availability, the shape, chart and
 * layout catalogues and the Table grid) and emits the same `insert-request` intents, so a host
 * routes it exactly like the ribbon tab and adds no command logic of its own.
 */
export declare function definePptxMobileInsert(registry: CustomElementRegistry): void;
//# sourceMappingURL=mobile-insert.d.ts.map