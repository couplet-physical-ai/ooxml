import type { OfficeOptionCategory, OptionsContext } from '../controls.js';
import type { BackstageOptions } from './backstage-options.js';
/** The option key of the Trust Center's font download toggle. */
export declare const FONT_DOWNLOADS_OPTION = "allowFontDownloads";
/** The toggle's info text (PowerPoint's, naming Word). */
export declare const FONT_DOWNLOADS_INFO = "When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Word.";
/**
 * File > Options > Trust Center shows the macro policy and the download setting for missing fonts.
 */
export declare function trustCategory(context: OptionsContext, options: BackstageOptions, macrosDisabled: boolean): OfficeOptionCategory;
