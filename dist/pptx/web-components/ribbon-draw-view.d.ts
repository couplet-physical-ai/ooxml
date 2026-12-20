import type { RibbonDrawIntent, RibbonDrawViewState } from '../render/index.js';
/** All Draw markup lives here. The host only reflects state and routes native intents. */
export declare function createRibbonDrawView(doc: Document, request: (intent: RibbonDrawIntent) => void): {
    group: HTMLElement;
    sync: (state: RibbonDrawViewState) => void;
    colors: HTMLDetailsElement;
    trigger: HTMLElement;
    placePalette: () => void;
};
//# sourceMappingURL=ribbon-draw-view.d.ts.map