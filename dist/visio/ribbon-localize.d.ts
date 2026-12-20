import type { OfficeGalleryState, OfficeUiGallery } from '../ribbon/gallery.js';
import { type VisioLocale } from './ribbon-locale.js';
/**
 * Gives a gallery its state with the caption in the ribbon's language. Lit draws a gallery's
 * caption, name and tooltip from its state, so translating the rendered text would not last, and
 * the caption would stay English under a translated name.
 */
export declare function setGalleryState(gallery: OfficeUiGallery, english: OfficeGalleryState, locale?: VisioLocale): void;
/** The locale of a ribbon last localized with `localizeRibbon`. */
export declare function ribbonLocale(ribbon: Element): VisioLocale;
/**
 * Translates the wording of `elements` in place: their attributes in `ATTRIBUTES` and the text of
 * their leaf elements. Add-in content and `data-user-text` (a document's own names) are kept.
 * Calling it again with another locale translates from the English originals.
 */
export declare function localizeWording(elements: Iterable<Element>, locale: VisioLocale): void;
/**
 * Translates the ribbon in place: tab names, group and command labels, tooltips, accessible names
 * and the shared ribbon's own File and collapse labels. Add-in tabs keep the host's wording.
 * Calling it again with another locale translates from the English originals.
 */
export declare function localizeRibbon(ribbon: HTMLElement, value: string | null | undefined): VisioLocale;
