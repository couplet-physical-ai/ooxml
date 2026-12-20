import type { ImagePptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types.js';
/**
 * Decode a local image File/Blob into a centred element, fitting the slide
 * without upscaling. Dimensions are slide pixels; image bytes are preserved.
 *
 * Resolves null for unsupported/unreadable images, invalid bounds, cancellation,
 * or unavailable browser APIs. Importing this module is safe outside a browser.
 * No slide, selection, history, clipboard, or network state is changed. The
 * caller must still validate its document/slide destination before committing.
 */
export declare function createImageElementFromFile(file: Blob, canvasSize: CanvasSize, signal?: AbortSignal): Promise<ImagePptxElement | null>;
//# sourceMappingURL=image-file-insertion.d.ts.map