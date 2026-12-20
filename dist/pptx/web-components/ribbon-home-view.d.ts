import type { RibbonHomeFamily, RibbonHomeIntent, RibbonHomeViewState } from '../render/index.js';
import type { HomeLayoutArtwork } from './ribbon-home-layout.js';
/** All Home markup lives here; the host only reflects state and routes intents. */
export declare function createRibbonHomeView(doc: Document, family: RibbonHomeFamily, request: (intent: RibbonHomeIntent) => void, popupChange: (id: string, open: boolean) => void, artwork: () => HomeLayoutArtwork | undefined): {
    root: HTMLDivElement;
    sync: (state: RibbonHomeViewState) => void;
    buttons: Map<string, HTMLElement>;
    anchor: (id: string) => HTMLElement | undefined;
};
//# sourceMappingURL=ribbon-home-view.d.ts.map