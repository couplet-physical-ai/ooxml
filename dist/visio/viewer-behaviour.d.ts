import type { TextReplacementOptions } from 'ooxml-core/text';
import { type VisioLocale } from './ribbon-locale.js';
import { type ScreenTipStyle } from './viewer-screen-tips.js';
/** Undo depth is bounded by the retained drawing snapshots (see EDIT_HISTORY_LIMITS). */
export declare const MAX_UNDO_LEVELS = 19;
/** The main tabs Customize Ribbon can hide; File is the backstage and always stays. */
export declare const CUSTOMIZABLE_TABS: readonly [readonly ['home', 'Home'], readonly ['insert', 'Insert'], readonly ['design', 'Design'], readonly ['data', 'Data'], readonly ['process', 'Process'], readonly ['review', 'Review'], readonly ['view', 'View'], readonly ['help', 'Help']];
export type CustomizableTab = (typeof CUSTOMIZABLE_TABS)[number][0];
/** The display languages, each named in its own language. */
export declare const DISPLAY_LANGUAGES: readonly (readonly [code: VisioLocale, name: string])[];
/** The Quick Access Toolbar's commands, in the order the title bar shows them. */
export declare const QUICK_ACCESS_COMMANDS: readonly [readonly ['save', 'Save'], readonly ['undo', 'Undo'], readonly ['redo', 'Redo']];
export type QuickAccessCommand = (typeof QUICK_ACCESS_COMMANDS)[number][0];
/**
 * The File > Options settings that change how the viewer behaves, remembered on this device. Every
 * value is a primitive so the options dialog edits the record directly: a tab or toolbar command
 * is a boolean named `tab-<id>` or `qat-<id>`.
 */
type TabSettings = {
    [K in CustomizableTab as `tab-${K}`]: boolean;
};
type QuickAccessSettings = {
    [K in QuickAccessCommand as `qat-${K}`]: boolean;
};
export interface VisioBehaviour extends TabSettings, QuickAccessSettings, TextReplacementOptions {
    screenTips: ScreenTipStyle;
    undoLevels: number;
    /** Floating text formatting toolbar on a right-click and on selected text. */
    miniToolbar: boolean;
    /** Hovering a style or theme in a gallery shows it on the drawing before it is applied. */
    livePreview: boolean;
    /** The in-place text editor grows to fit text taller than its shape. */
    autoSizeText: boolean;
    /** Display language of the ribbon; empty follows the host, the page and the browser. */
    displayLanguage: VisioLocale | '';
    /** The browser's spell checker underlines mistakes in the in-place text editor. */
    checkSpelling: boolean;
    /** Open the External Data window after Quick Import or Custom Import. */
    showExternalDataAfterImport: boolean;
    /** Keep a copy of a drawing with unsaved changes in this browser (off unless chosen). */
    autoRecover: boolean;
    /** Minutes between AutoRecover copies. */
    autoRecoverMinutes: number;
    /**
     * Trust Center: download missing fonts (Google Fonts) when the host left `googleFonts` unset.
     * Off unless the reader turns it on; a host value overrides it (`fonts/font-download-policy`).
     */
    allowFontDownloads: boolean;
}
export declare const DEFAULT_BEHAVIOUR: Readonly<VisioBehaviour>;
/**
 * `source` (a saved record, or the dialog's values) laid over `base`: a value of the wrong type is
 * ignored, a number is clamped, and nothing outside the settings above is kept.
 */
export declare function mergeBehaviour(base: Readonly<VisioBehaviour>, source: Readonly<Record<string, unknown>>): VisioBehaviour;
/** The behaviour saved on this device (storage may be unavailable or hold junk). */
export declare function readBehaviour(): VisioBehaviour;
export declare function writeBehaviour(behaviour: VisioBehaviour): void;
/** Whether two behaviours differ in any setting. */
export declare const behaviourChanged: (a: VisioBehaviour, b: VisioBehaviour) => boolean;
export {};
