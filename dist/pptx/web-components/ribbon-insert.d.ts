import type { RibbonInsertIntent, RibbonInsertState } from '../render/index.js';
export type RibbonInsertRequestEvent = CustomEvent<RibbonInsertIntent>;
export interface PptxUiRibbonInsertElement extends HTMLElement {
    state: RibbonInsertState;
    /** Return focus to a control by its public id, e.g. after a native dialog closes. */
    focusControl(id: string): void;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-ribbon-insert': PptxUiRibbonInsertElement;
    }
}
/** Controlled Insert chrome; document mutation, dialogs and history stay with the host. */
export declare function definePptxRibbonInsert(registry: CustomElementRegistry): void;
//# sourceMappingURL=ribbon-insert.d.ts.map