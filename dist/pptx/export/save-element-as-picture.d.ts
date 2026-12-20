import type { RasterizeElementOptions } from './rasterize-element.js';
/**
 * Build the default download name for a saved element picture, e.g.
 * `My Shape.png` or `Picture 1.png` when the element has no display name.
 *
 * @param elementName - The element's own name/title, when the host tracks one.
 * @param fallbackLabel - A translated generic label ("Picture", "Shape", ...)
 *   used when `elementName` is empty; each binding supplies its own
 *   translator so the fallback is localised without this module importing i18n.
 */
export declare function elementPictureFilename(elementName: string | undefined, fallbackLabel: string): string;
/**
 * Rasterise `node` (an attached element, `naturalWidth` x `naturalHeight` CSS
 * pixels) and immediately download it as a PNG.
 *
 * @param node - The mounted DOM node for the single element (not the whole slide).
 * @param naturalWidth - The element's un-scaled width in CSS pixels.
 * @param naturalHeight - The element's un-scaled height in CSS pixels.
 * @param doc - The owner document (matches `rasterizeElement`'s signature; a
 *   presentation-mode or popped-out window may render into a different one).
 * @param filename - The suggested download name; sanitized by `downloadBlob`.
 * @param options - Forwarded to `rasterizeElement` (scale, background,
 *   the binding's `html2canvasFallback` driver, etc.).
 */
export declare function saveElementAsPicture(node: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, filename: string, options: RasterizeElementOptions): Promise<void>;
/**
 * Rasterise `node` to a PNG data URL rather than downloading it: the same
 * pipeline as {@link saveElementAsPicture}, for Paste Special / Paste
 * Options's "Picture" format, which needs the pixels as an embeddable
 * `imageData` string, not a file on disk.
 *
 * @param node - The mounted DOM node for the single element (not the whole slide).
 * @param naturalWidth - The element's un-scaled width in CSS pixels.
 * @param naturalHeight - The element's un-scaled height in CSS pixels.
 * @param doc - The owner document.
 * @param options - Forwarded to `rasterizeElement`.
 */
export declare function rasterizeElementToDataUrl(node: HTMLElement, naturalWidth: number, naturalHeight: number, doc: Document, options: RasterizeElementOptions): Promise<string>;
//# sourceMappingURL=save-element-as-picture.d.ts.map