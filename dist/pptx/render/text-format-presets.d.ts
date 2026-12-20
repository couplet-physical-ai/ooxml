/**
 * text-format-presets.ts: Home-tab text formatting preset catalogues shared
 * by every binding's toolbar.
 *
 * Pure data: the font family and font size dropdown lists, the
 * character-spacing and line-spacing preset lists, and the change-case
 * option list (the actual case-rewrite logic lives in
 * {@link "./text-case-transform"}; this module only supplies the dropdown's
 * i18n-keyed option list). Each binding renders its own dropdowns from these.
 *
 * @module render/text-format-presets
 */
import type { ChangeCaseMode } from './text-case-transform.js';
/**
 * Regular-text font sizes are stored in slide/CSS pixels in the shared model,
 * while PowerPoint's font controls and the preset list below use points.
 */
export declare function textFontSizePxToPt(fontSizePx: number): number;
/** Convert a PowerPoint font-control value in points to the model's pixels. */
export declare function textFontSizePtToPx(fontSizePt: number): number;
/**
 * Font families offered by the Home-tab font dropdown, alphabetically.
 *
 * Covers the families PowerPoint's own list leads with (the Office UI faces,
 * the Aptos family that replaced Calibri as the default theme font, and the
 * classic Windows/Mac core fonts) plus the handful of web faces decks
 * routinely arrive with. Entries the host cannot resolve simply fall back
 * through the CSS font stack, so listing a family costs nothing but gives the
 * user a name to pick when the deck already references it.
 */
export declare const COMMON_FONT_FAMILIES: readonly string[];
/** Font sizes (pt) offered by the Home-tab size dropdown. */
export declare const COMMON_FONT_SIZES: readonly number[];
/**
 * Step a point size one rung along PowerPoint's font-size ladder
 * ({@link COMMON_FONT_SIZES}), for the Ctrl+Shift+>/< and Ctrl+]/[ shortcuts.
 *
 * A size that already sits on the ladder moves to its neighbour. A size
 * between two rungs (or authored outside the ladder entirely, which happens
 * constantly with real decks) moves to the nearest rung in the requested
 * direction, exactly like PowerPoint's own Increase/Decrease Font Size: a
 * point size of 13 increases to 14, not to 16. Past either end of the ladder
 * the size clamps at that end (96pt does not grow further, 8pt does not
 * shrink further) rather than stepping outside it, matching the Angular
 * binding's pre-existing `steppedFontSizePt`, which this supersedes so the
 * other four bindings stop hand-porting it.
 */
export declare function stepFontSizePt(currentPt: number, direction: 'increase' | 'decrease'): number;
/** One character-spacing preset (value in 1/100 pt, OOXML `spc` units). */
export interface CharacterSpacingOption {
    /** English fallback label (render sites may prefer `t(i18nKey)`). */
    label: string;
    /** Shared-i18n dictionary key for the label. */
    i18nKey: string;
    /** Spacing value applied to `textStyle.characterSpacing`. */
    value: number;
}
/** Character-spacing presets for the toolbar dropdown. */
export declare const CHARACTER_SPACING_OPTIONS: readonly CharacterSpacingOption[];
/** One line-spacing preset (multiplier applied to `textStyle.lineSpacing`). */
export interface LineSpacingOption {
    label: string;
    value: number;
}
/** Line-spacing presets for the paragraph dropdown. */
export declare const LINE_SPACING_OPTIONS: readonly LineSpacingOption[];
/** One change-case dropdown option. */
export interface ChangeCaseOption {
    value: ChangeCaseMode;
    /** Shared-i18n dictionary key for the label. */
    i18nKey: string;
}
/** Change-case options in menu order (matches PowerPoint's ordering). */
export declare const CHANGE_CASE_OPTIONS: readonly ChangeCaseOption[];
//# sourceMappingURL=text-format-presets.d.ts.map