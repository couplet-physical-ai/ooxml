import type { PendingMediaPart } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { PictureCodec } from './canvas-raster-codec.js';
import { type PictureTarget } from './picture-image-edit.js';
/** Word's resolutions: HD, Print, Web and E-mail. */
export declare const COMPRESS_PPI: readonly [330, 220, 150, 96];
export declare const DEFAULT_COMPRESS_PPI = 220;
export interface PictureCompressHost {
    view(): EditorView | undefined;
    media(partName: string): Uint8Array | undefined;
    newMediaPartName(contentType: string): string;
    stageMedia(partName: string, part: PendingMediaPart): void;
    pendingMedia: Map<string, PendingMediaPart>;
    codec?(): PictureCodec | undefined;
    refresh?(): void;
}
export interface CompressChoice {
    ppi: number;
    onlyThisPicture: boolean;
    deleteCroppedAreas: boolean;
}
export interface CompressReport {
    /** Pictures that now show a compressed image. */
    compressed: number;
    /** Pictures left as they were: other formats, already small, or too large to read. */
    skipped: number;
    /** How many of the skipped ones the user may not edit (protection, a locked control). */
    refused: number;
    /** What the document shrinks by: nothing for an image that another picture still shows. */
    bytesSaved: number;
    /** What kept a compressed image out of the document, such as a room that takes none. */
    error?: Error;
    /** The run stopped before it was applied (the document moved on, or it was cancelled). */
    aborted?: boolean;
}
/** The pictures a run covers: the selected one, or every picture of the part being edited. */
export declare function pictureTargets(view: EditorView, onlyThisPicture: boolean): PictureTarget[];
/** What a run would do with `targets`: compress, leave for their format, or not be allowed to. */
export declare function planCompression(view: EditorView, targets: readonly PictureTarget[]): {
    compress: PictureTarget[];
    unsuitable: number;
    refused: number;
};
/** Compresses `targets` of the present document and applies the result as one undo step. */
export declare function compressPictures(host: PictureCompressHost, view: EditorView, targets: readonly PictureTarget[], choice: CompressChoice, signal?: AbortSignal): Promise<CompressReport>;
