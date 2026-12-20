import type { RibbonTransitionsIntent, RibbonTransitionsViewState } from '../render/index.js';
type Request = (intent: RibbonTransitionsIntent) => void;
/** All Transitions markup lives here. The host only reflects state and routes native intents. */
export declare function createRibbonTransitionsView(doc: Document, request: Request): {
    layout: HTMLElement[];
    sync: (state: RibbonTransitionsViewState) => void;
};
export {};
//# sourceMappingURL=ribbon-transitions-view.d.ts.map