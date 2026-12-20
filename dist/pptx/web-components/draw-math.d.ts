import type { PptxDrawHostOptions } from '../render/draw-canvas.js';
export declare function recognizeDrawEquation(options: Omit<Parameters<typeof openDrawEquation>[0], 'latex'> & {
    provider: NonNullable<PptxDrawHostOptions['recognizeMath']>;
    strokes: Parameters<NonNullable<PptxDrawHostOptions['recognizeMath']>>[0];
    isCurrent: () => boolean;
}): Promise<boolean>;
/** Mount the same equation fields Word and Excel use inside a modal dialog. */
export declare function openDrawEquation(options: {
    root: HTMLElement;
    latex: string;
    t: (key: string) => string;
    signal: AbortSignal;
    insert: (omml: Record<string, unknown>) => void;
}): boolean;
//# sourceMappingURL=draw-math.d.ts.map