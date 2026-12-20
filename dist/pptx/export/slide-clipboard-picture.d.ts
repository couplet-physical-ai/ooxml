import type { PptxHandler, PptxSlide } from 'ooxml-core/pptx';
/** Render from the copied slide, including its master shapes. The first
 * selected slide need not be visible or mounted on the editor's canvas. */
export declare function slideClipboardPicture(handler: PptxHandler, slides: PptxSlide[], index: number): Promise<Blob | null>;
//# sourceMappingURL=slide-clipboard-picture.d.ts.map