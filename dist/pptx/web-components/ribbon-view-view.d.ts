import type { RibbonViewIntent, RibbonViewState } from '../render/index.js';
/** All View markup lives here. The host only reflects state and routes native intents. */
export declare function createRibbonViewView(doc: Document, request: (intent: RibbonViewIntent) => void, openZoom: () => void, onColorMode?: () => void): {
    layout: (state: RibbonViewState) => HTMLElement[];
    sync: (state: RibbonViewState) => void;
};
//# sourceMappingURL=ribbon-view-view.d.ts.map