import { type OfficeOptionCategory } from '../controls.js';
import { MAX_UNDO_LEVELS } from './viewer-behaviour.js';
import { type VisioLocale } from './ribbon-locale.js';
export { MAX_UNDO_LEVELS };
/**
 * Visio's File > Options categories, in Visio's order, built from the shared Office categories.
 * User name and Initials (the local profile, also the identity in a shared session) and Office
 * Theme (the status bar's look) are honoured, and so is everything below that says so by being
 * enabled: ScreenTips, the Mini Toolbar, Live Preview, undo levels, text auto-size, spelling, the
 * display language and which ribbon tabs and Quick Access Toolbar commands are shown. A setting the
 * viewer cannot honour is shown disabled with the reason.
 */
export declare const VISIO_OPTION_CATEGORIES: readonly OfficeOptionCategory[];
/**
 * The categories for a display language and the host's font download decision: the Trust
 * Center is rebuilt in that language and locked when the host set `googleFonts`.
 */
export declare function visioOptionCategories(locale: VisioLocale, fontDownloadsLocked?: boolean, manageAddIns?: () => void, macrosDisabled?: boolean): readonly OfficeOptionCategory[];
