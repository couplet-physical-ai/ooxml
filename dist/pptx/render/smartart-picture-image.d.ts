import type { PptxSmartArtDrawingShape } from 'ooxml-core/pptx';
export declare const needsSmartArtPictureRefresh: (shape: PptxSmartArtDrawingShape) => boolean;
/** Native bindings invalidate only their mounted image once asynchronous pixel paint is ready. */
export declare function refreshSmartArtPictureImage(event: {
    currentTarget: EventTarget | null;
}, source?: PptxSmartArtDrawingShape): void;
/** Self-contained image descriptors are shared by every native framework template. */
export declare function smartArtPictureImage(shape: PptxSmartArtDrawingShape): string | undefined;
//# sourceMappingURL=smartart-picture-image.d.ts.map