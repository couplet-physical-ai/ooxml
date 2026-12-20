import type { InkPen } from 'ooxml-core/drawingml';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { InkMathRecognizer } from '../../ink/math-recognizer.js';
import type { ViewerMode } from '../types.js';
export declare const DRAW_CANVAS_SCOPE = "[data-pptx-theme-root]";
export declare const DRAW_CANVAS_CHANGE = "pptx-draw-canvas-change";
export declare const DRAW_STAGE = "[data-pptx-viewport] [aria-roledescription=\"slide\"]";
interface DrawCanvasState {
    slides: readonly PptxSlide[];
    index: number;
    mode: ViewerMode;
    canEdit: boolean;
    editingTemplate?: boolean;
}
export interface DrawCanvasPort {
    readonly missingCommit?: boolean;
    getSlide(): PptxSlide | undefined;
    replaceElements(slide: PptxSlide, elements: PptxElement[], selectedId: string | null): void;
}
export declare function createDrawCanvasPort(read: () => DrawCanvasState, getCommit?: () => ((slides: PptxSlide[], selectedId: string | null) => void) | undefined): DrawCanvasPort;
export type DrawPenPreset = InkPen;
export interface PptxDrawHostOptions {
    penPreferences?: {
        read(): unknown;
        write(presets: readonly DrawPenPreset[]): void;
    };
    /**
     * Called only on an explicit Ink to Math request, with selected slide-local coordinates. Overrides
     * for this viewer the recognizer set for every product with `setInkMathRecognizer`.
     */
    recognizeMath?: InkMathRecognizer;
}
export declare function notifyDrawCanvas(root: HTMLElement): void;
export declare function attachDrawCanvas(root: HTMLElement, port: DrawCanvasPort): () => void;
export declare function configurePptxDraw(root: HTMLElement, settings: PptxDrawHostOptions): () => void;
export declare function drawCanvasPort(root: HTMLElement): DrawCanvasPort | undefined;
export declare function drawHostOptions(root: HTMLElement): PptxDrawHostOptions | undefined;
export {};
//# sourceMappingURL=draw-canvas.d.ts.map