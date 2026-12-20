import type { PptxElement, PptxImageLikeElement, PptxSlide } from 'ooxml-core/pptx';
import type { PictureDialogContext } from './picture-ribbon.js';
/** The selected pictures on the picture's slide that may be converted. */
export declare function pictureLayoutTargets(slide: PptxSlide, primary: PptxImageLikeElement, selectedIds: readonly string[] | undefined): PptxImageLikeElement[];
/** `elements` with the converted pictures removed and the diagram at the topmost one's place. */
export declare function replacePicturesWithDiagram(elements: readonly PptxElement[], pictures: readonly PptxImageLikeElement[], diagram: PptxElement): PptxElement[];
export declare function choosePictureLayout(context: PictureDialogContext): Promise<void>;
//# sourceMappingURL=picture-layout-dialog.d.ts.map