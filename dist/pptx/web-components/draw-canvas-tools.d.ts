import type { PptxSlide } from 'ooxml-core/pptx';
import type { SlideInkStroke } from 'ooxml-core/pptx/editor/ink';
export declare function createCanvasInkTools(root: HTMLElement, handlers: {
    onSelection: () => void;
    onDelete: () => void;
}): {
    readonly stage: HTMLElement | undefined;
    readonly selection: SlideInkStroke[];
    readonly armed: boolean;
    readonly hasInk: boolean;
    all: () => SlideInkStroke[];
    sync(next: PptxSlide | undefined): boolean;
    arm(value: boolean): void;
    pencil(active: boolean): void;
    dispose(): void;
};
//# sourceMappingURL=draw-canvas-tools.d.ts.map