import type { EditorView } from 'prosemirror-view';
import type { InlineImage, PendingMediaPart } from 'ooxml-core/docx';
/** Raster formats Word stores directly; SVG would need a PNG fallback part, which is not produced. */
export declare const PICTURE_TYPES: Record<string, string>;
/** A package part name for a newly inserted picture that cannot collide with existing media. */
export declare function newPicturePartName(contentType: string): string;
/** Scales `width`×`height` down (never up) to fit `maxWidth`, keeping the aspect ratio. */
export declare function fitPicture(width: number, height: number, maxWidth: number): {
    widthPx: number;
    heightPx: number;
};
/** Reads a Blob's bytes, falling back to FileReader where `Blob.arrayBuffer` is unavailable. */
export declare function readBytes(file: Blob): Promise<Uint8Array>;
/** Reads a picture's natural pixel size in the browser. */
export declare function pictureSize(file: Blob): Promise<{
    width: number;
    height: number;
}>;
/** Prepares an inline picture and the media bytes that must be written with it on save. */
/** Draws an SVG to a PNG (Word keeps a raster fallback beside every SVG picture). */
export declare function rasterizeSvg(svg: Uint8Array): Promise<{
    png: Uint8Array;
    width: number;
    height: number;
}>;
export interface StagedPicture {
    image: InlineImage;
    media: PendingMediaPart;
    /** For SVG pictures: the SVG original, stored alongside the PNG fallback in `media`. */
    svg?: PendingMediaPart;
}
/** Prepares an inline picture and the media bytes that must be written with it on save. */
export declare function stagePicture(file: File, maxWidthPx: number, partNameFor?: typeof newPicturePartName): Promise<StagedPicture>;
/** Inserts an inline picture at the selection, replacing any selected content. */
export declare function insertPicture(view: EditorView, image: InlineImage): boolean;
/** Replaces the selection with all pictures in a single edit. */
export declare function insertPictures(view: EditorView, images: readonly InlineImage[]): boolean;
