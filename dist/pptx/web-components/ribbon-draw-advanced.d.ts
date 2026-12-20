import type { RibbonDrawIntent, RibbonDrawViewState } from '../render/ribbon-draw-state.js';
export declare function mountRibbonDrawAdvanced(host: HTMLElement, state: () => RibbonDrawViewState, request: (intent: RibbonDrawIntent) => void): {
    sync: () => void;
    toolChanged(): void;
    dispose(): void;
};
//# sourceMappingURL=ribbon-draw-advanced.d.ts.map