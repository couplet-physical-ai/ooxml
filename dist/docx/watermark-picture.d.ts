import type { PendingMediaPart } from 'ooxml-core/docx';
import type { WatermarkPicture } from './watermark-dialog.js';
/**
 * Reads a picture chosen for a watermark and hands its bytes to `stage` under a new media part
 * name, so the next save writes them. Its natural size is in points at 96 dpi.
 */
export declare function stageWatermarkPicture(file: File, partNameFor: (contentType: string) => string, stage: (partName: string, part: PendingMediaPart) => void): Promise<WatermarkPicture>;
/** The natural size in points of picture bytes already in the document, or undefined. */
export declare function watermarkPictureSize(bytes: Uint8Array | undefined, contentType: string): Promise<{
    widthPt: number;
    heightPt: number;
} | undefined>;
