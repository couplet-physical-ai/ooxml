/**
 * Crop mode's lifecycle, shared so every binding enters, commits and cancels
 * it the same way:
 *
 * - Enter: the Crop ribbon button, the picture context menu's Crop entry.
 *   Only a croppable picture ({@link canCropElement}) enters.
 * - While in crop mode, handle and pan drags update the picture LIVE (so the
 *   renderer shows the new `a:srcRect` as it changes) without recording undo.
 * - Enter, a click outside the picture, selecting something else, or pressing
 *   the Crop button again COMMITS: one undo step from the snapshot taken on
 *   entry to the current state (none when nothing changed).
 * - Escape CANCELS: the snapshot is written back and no undo step is left.
 *
 * @module render/picture-crop/crop-session
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CropElementUpdate, CropInsets, CropRect } from './crop-geometry.js';
/** A picture PowerPoint would let you crop: image-like and not `noCrop`-locked. */
export declare function canCropElement(el: PptxElement | null | undefined): boolean;
/** The snapshot a crop session restores on cancel. */
export interface CropSession {
    elementId: string;
    original: CropElementUpdate;
    /** Insets the picture did not carry at all (no `a:srcRect` opinion). */
    absentInsets: readonly (keyof CropInsets)[];
}
/**
 * The cancel update: the snapshot, with insets the picture never had written
 * back as `undefined` rather than 0, so a cancelled session leaves the element
 * (and any serialised history snapshot of it) exactly as it was.
 */
export type CropRestoreUpdate = CropRect & {
    [K in keyof CropInsets]: number | undefined;
};
/** Start crop mode on `el`, or null when it cannot be cropped. */
export declare function startCropSession(el: PptxElement | null | undefined): CropSession | null;
/** The update that undoes every change made during the session. */
export declare function cancelCropUpdate(session: CropSession): CropRestoreUpdate;
/** Whether the element differs from the session's snapshot (so commit records undo). */
export declare function cropSessionChanged(session: CropSession, el: PptxElement): boolean;
/** What a key press means in crop mode. */
export type CropModeKeyAction = 'commit' | 'cancel' | null;
/** Enter commits, Escape cancels, anything else is not crop mode's business. */
export declare function cropModeKeyAction(key: string): CropModeKeyAction;
/** The ribbon Crop button's label and the crop-menu entries, as i18n keys. */
export declare const CROP_LABEL_KEY = "pptx.image.crop";
export declare const CROP_FILL_LABEL_KEY = "pptx.image.cropFill";
export declare const CROP_FIT_LABEL_KEY = "pptx.image.cropFit";
export declare const CROP_ASPECT_LABEL_KEY = "pptx.image.cropToAspectRatio";
export declare const CROP_HANDLE_ARIA_KEY = "pptx.image.cropHandle";
export declare const CROP_MODE_HINT_KEY = "pptx.image.cropModeHint";
//# sourceMappingURL=crop-session.d.ts.map