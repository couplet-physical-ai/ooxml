import type { PresentToolbarIntent, PresentToolbarViewState } from '../render/index.js';
export interface PresentToolbarView {
    bar: HTMLElement;
    render(state: PresentToolbarViewState): void;
    /** Update the elapsed readout; ticks call this once a second. */
    renderElapsed(startTime: number | null): void;
    /** Close the colour palettes and the More panel. */
    closePalettes(): void;
}
/** Build the show toolbar DOM once from the shared inventory; `render` only patches. */
export declare function createPresentToolbarView(doc: Document, emit: (intent: PresentToolbarIntent) => void): PresentToolbarView;
//# sourceMappingURL=present-toolbar-view.d.ts.map