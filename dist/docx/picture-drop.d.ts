import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** The picture files a drop or paste carries, in order. */
export declare function pictureFiles(data: DataTransfer | null | undefined): File[];
/** Whether a drag may carry a picture file; during `dragover` only the item types are readable. */
export declare function dragHasPicture(data: DataTransfer | null | undefined): boolean;
export interface PictureDropHost {
    /** The editable body view, or undefined while the document cannot take a picture here. */
    editableView(): EditorView | undefined;
    /** Puts the caret at a viewport point on the pages; false to fall back to the view's own hit. */
    placeCaret?(clientX: number, clientY: number): boolean;
    insert(file: File): Promise<boolean>;
}
/**
 * Listens on the canvas, which holds both the Draft paper and the Print Layout pages, so a drop
 * anywhere on the page lands at the nearest text position. Runs in the capture phase, ahead of
 * ProseMirror's own drop handling, and stops the event so a host page's drop-to-open does not
 * also open the file.
 */
export declare function attachPictureDrop(canvas: HTMLElement, host: PictureDropHost): () => void;
/**
 * Pastes a copied picture file (an image with no text or HTML alongside it) as a new picture, in
 * the views `accepts` (the body; headers and notes keep the default paste).
 */
export declare function pictureClipboardPlugin(accepts: (view: EditorView) => boolean, insert: (file: File) => Promise<boolean>): Plugin;
