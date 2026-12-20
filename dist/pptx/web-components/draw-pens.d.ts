import type { DrawPenPreset, PptxDrawHostOptions } from '../render/draw-canvas.js';
import type { RibbonDrawIntent, RibbonDrawViewState } from '../render/ribbon-draw-state.js';
/** The saved pens a deck can use: the shared gallery rules, with PowerPoint's 1 px minimum. */
export declare function normalizeDrawPens(value: unknown): DrawPenPreset[];
export declare function createDrawPens(options: {
    doc: Document;
    state: () => RibbonDrawViewState;
    host: () => PptxDrawHostOptions | undefined;
    t: (key: string) => string;
    request: (intent: RibbonDrawIntent) => void;
    activate: (kind: DrawPenPreset['kind']) => void;
}): {
    group: HTMLElement;
    sync(): void;
};
//# sourceMappingURL=draw-pens.d.ts.map