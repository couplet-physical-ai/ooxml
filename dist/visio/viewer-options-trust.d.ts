import type { OfficeOptionCategory } from '../controls.js';
import { type VisioLocale } from './ribbon-locale.js';
/** The Trust Center toggle's key in the options values and the saved behaviour. */
export declare const FONT_DOWNLOADS_KEY = "allowFontDownloads";
/**
 * Visio's File > Options > Trust Center, PowerPoint's wording with one setting: whether fonts
 * that are neither installed nor embedded are downloaded. `locked` is the host's decision
 * (`fontDownloadLock(googleFonts)`): when set, the toggle is read-only and says why.
 */
export declare function visioTrustCategory(locale?: VisioLocale, locked?: boolean, macrosDisabled?: boolean): OfficeOptionCategory;
