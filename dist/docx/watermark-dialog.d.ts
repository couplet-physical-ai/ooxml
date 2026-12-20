import type { FormatDialog } from './font-dialog.js';
import { type AnyWatermark } from './watermark-commands.js';
/** A picture chosen for a watermark, staged for saving, with its natural size in points. */
export interface WatermarkPicture {
    partName: string;
    contentType: string;
    widthPt: number;
    heightPt: number;
    title?: string;
}
export interface WatermarkHost {
    current(): AnyWatermark | undefined;
    canEdit(): boolean;
    /** Sets the watermark in every header; undefined removes it. */
    apply(spec: AnyWatermark | undefined): void;
    /** Stages a chosen picture file; rejects for a format Word pictures cannot use. */
    stagePicture?(file: File): Promise<WatermarkPicture>;
    /** The natural size of a picture already in the document, for rescaling it. */
    pictureSize?(partName: string, contentType: string): Promise<{
        widthPt: number;
        heightPt: number;
    } | undefined>;
    /** The text area Auto scale fits the picture to, in points. */
    textArea?(): {
        widthPt: number;
        heightPt: number;
    };
    restoreFocus(): void;
    reportError?(cause: unknown): void;
}
/** Word's Printed Watermark: none, a picture (scale and washout), or text (font, colour, layout). */
export declare function createWatermarkDialog(host: WatermarkHost): FormatDialog;
