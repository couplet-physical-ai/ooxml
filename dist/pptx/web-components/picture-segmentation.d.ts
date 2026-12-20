import type { PptxBackgroundRemoval, PptxBackgroundRemovalMark } from 'ooxml-core/pptx';
export interface PictureMarks {
    foreground: readonly PptxBackgroundRemovalMark[];
    background: readonly PptxBackgroundRemovalMark[];
}
export declare const MAX_PICTURE_MARKS = 128;
/** Flood from the image edge and remove strokes. Keep strokes are barriers. */
export declare function segmentPicture(image: ImageData, marks: PictureMarks): {
    mask: ImageData;
    removal: PptxBackgroundRemoval;
};
//# sourceMappingURL=picture-segmentation.d.ts.map