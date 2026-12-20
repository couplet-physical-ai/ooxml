import type { DocumentModel, PendingMediaPart } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface PictureChangeHost {
    view(): EditorView | undefined;
    locale(): EditorLocale;
    /** The document's protection, to name it when it is what refuses the command. */
    protection(): DocumentModel['protection'];
    newMediaPartName(contentType: string): string;
    stageMedia(partName: string, part: PendingMediaPart): void;
    pendingMedia: Map<string, PendingMediaPart>;
    reportError(error: Error): void;
    refresh?(): void;
}
/** The raster types Change Picture takes, found by content and not by the file's name or type. */
export declare function readReplacement(source: Blob, locale: EditorLocale): Promise<{
    part: PendingMediaPart;
    widthPx: number;
    heightPx: number;
}>;
/**
 * Changes the picture selected in `chosen`, the editor as it was when the user gave the command, to
 * `source`; false when nothing changed.
 */
export declare function changePicture(host: PictureChangeHost, source: Blob, chosen?: import("prosemirror-state").EditorState | undefined): Promise<boolean>;
/** The first picture on the clipboard, or undefined when it holds none. */
export declare function clipboardPicture(): Promise<Blob | undefined>;
export declare function changePictureFromClipboard(host: PictureChangeHost, chosen?: import("prosemirror-state").EditorState | undefined): Promise<boolean>;
