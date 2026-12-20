/**
 * Paste Special (Ctrl+Alt+V) and the Paste Options mini-toolbar PowerPoint
 * shows right after an ordinary paste. Both surfaces offer the same four
 * choices, applied to the just-pasted clone: Keep Source Formatting, Use
 * Destination Theme, Picture, Keep Text Only.
 *
 * This viewer's clipboard is an in-memory element snapshot (see
 * `element-clipboard.ts`), not real OS clipboard formats, so "Paste Special"
 * here means "how should the clone that `cloneElementForPaste` already
 * produced be reshaped", not "which of several MIME payloads to decode".
 * Three of the four formats are pure element transforms and live here; the
 * fourth (Picture) needs a DOM rasterization step only a binding can perform,
 * so this module only builds the resulting element once the binding hands it
 * a rendered data URL (see {@link buildRasterPictureElement}).
 *
 * @module render/paste-special
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** The four paste formats PowerPoint's Paste Options / Paste Special offer. */
export type PasteSpecialFormat = 'keep-source-formatting' | 'use-destination-theme' | 'picture' | 'keep-text-only';
/** One entry in the Paste Special dialog / Paste Options toolbar. */
export interface PasteSpecialOption {
    id: PasteSpecialFormat;
    /** i18n key; the binding translates it with its own translator. */
    labelKey: string;
}
/**
 * The four options, in the order PowerPoint's Paste Options toolbar shows
 * them (Keep Source Formatting is the default/first icon).
 */
export declare const PASTE_SPECIAL_OPTIONS: readonly PasteSpecialOption[];
/** Whether `element` carries any text "Keep Text Only" could keep. */
export declare function pasteElementHasText(element: PptxElement): boolean;
/**
 * Apply `format` to an already-cloned pasted element (fresh id and cascade
 * offset already applied by `cloneElementForPaste`). `keep-source-formatting`
 * and `picture` are no-ops here: the former is the clone as-is, the latter is
 * built separately by {@link buildRasterPictureElement} once the binding has
 * rasterized it.
 */
export declare function applyPasteSpecialFormat(element: PptxElement, format: PasteSpecialFormat): PptxElement;
/**
 * Build the "Picture" paste result: the pasted element's own id/position/
 * rotation, but reduced to a flattened raster image. The binding rasterizes
 * the mounted clone's DOM node (the same `rasterizeElement` pipeline
 * `save-as-picture.ts` uses) and hands the resulting data URL here; this
 * function only assembles the resulting element so the decision of what a
 * "Picture" paste contains stays in one place for all five bindings.
 */
export declare function buildRasterPictureElement(element: PptxElement, dataUrl: string): PptxElement;
//# sourceMappingURL=paste-special.d.ts.map