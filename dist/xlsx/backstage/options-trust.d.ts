import type { OfficeOptionCategory, OptionsContext } from '../../controls.js';
/** The option key of the font download toggle. */
export declare const FONT_DOWNLOADS_OPTION = "allowFontDownloads";
export declare function trustCategory(context: OptionsContext, locked: boolean, locale: string, macrosDisabled: boolean): OfficeOptionCategory;
