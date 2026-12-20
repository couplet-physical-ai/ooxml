/**
 * Pure (framework-agnostic) helpers for the advanced text panel.
 *
 * Readers extract advanced text values from a PptxElement (with sensible
 * defaults); patch-builders produce shallow-merge-ready `Partial<PptxElement>`
 * objects for each binding's element-update path.
 *
 * Covers character spacing, line spacing, paragraph alignment + spacing,
 * indent, text direction, and vertical anchor. Each binding renders the
 * value/label option lists into its own template / JSX.
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
/**
 * The advanced text properties surfaced to the panel.
 *
 * Covers: character spacing, line spacing, paragraph alignment + spacing,
 * indent, text direction, and vertical anchor.
 */
export interface TextAdvancedState {
    /** Character spacing in hundredths of a point (0 = normal). */
    characterSpacing: number;
    /** Line spacing multiplier (1.0 = single). */
    lineSpacing: number;
    /** Exact line spacing in points, or null when using multiplier mode. */
    lineSpacingExactPt: number | null;
    /** Paragraph spacing before in px. */
    paragraphSpacingBefore: number;
    /** Paragraph spacing after in px. */
    paragraphSpacingAfter: number;
    /** Paragraph text alignment. */
    align: NonNullable<TextStyle['align']>;
    /** Vertical anchor within the text body. */
    vAlign: NonNullable<TextStyle['vAlign']>;
    /** Paragraph first-line indent in px. */
    paragraphIndent: number;
    /** Paragraph left margin in px. */
    paragraphMarginLeft: number;
    /** Body text direction. */
    textDirection: NonNullable<TextStyle['textDirection']>;
    /** Right-to-left paragraph/run direction. */
    rtl: boolean;
}
/** Available text direction options (value/label pairs). */
export declare const TEXT_DIRECTION_OPTIONS: Array<[NonNullable<TextStyle['textDirection']>, string]>;
/** Available paragraph alignment options. */
export declare const ALIGN_OPTIONS: Array<[NonNullable<TextStyle['align']>, string]>;
/** Available vertical anchor options. */
export declare const VALIGN_OPTIONS: Array<[NonNullable<TextStyle['vAlign']>, string]>;
/**
 * Extract the TextAdvancedState from a PptxElement.
 * Returns sensible defaults when the element carries no text properties.
 */
export declare function textAdvancedStateOf(el: PptxElement): TextAdvancedState;
/**
 * Extract TextAdvancedState from a raw TextStyle, without needing the element.
 */
export declare function textAdvancedStateFromStyle(ts: TextStyle | undefined): TextAdvancedState;
/**
 * Changes to apply to textStyle from the advanced panel.
 * Every key maps 1-to-1 to TextStyle fields.
 */
export type TextAdvancedChanges = Partial<Pick<TextStyle, 'characterSpacing' | 'lineSpacing' | 'lineSpacingExactPt' | 'paragraphSpacingBefore' | 'paragraphSpacingAfter' | 'align' | 'vAlign' | 'paragraphIndent' | 'paragraphMarginLeft' | 'textDirection' | 'rtl'>>;
/**
 * Build a Partial<PptxElement> that merges the given TextAdvancedChanges into
 * the element's existing textStyle without dropping any other textStyle fields.
 *
 * Safe to pass directly to each binding's element-update path.
 */
export declare function textAdvancedPatch(el: PptxElement, changes: TextAdvancedChanges): Partial<PptxElement>;
/**
 * Patch to update character spacing only.
 * `spacing` is in hundredths of a point (e.g. 100 = 1pt).
 */
export declare function characterSpacingPatch(el: PptxElement, spacing: number): Partial<PptxElement>;
/**
 * Patch to update line spacing.
 * When `exactPt` is provided (non-null), sets `lineSpacingExactPt` and clears
 * the multiplier field. When null, sets the multiplier and clears exact-pt.
 */
export declare function lineSpacingPatch(el: PptxElement, multiplier: number, exactPt: number | null): Partial<PptxElement>;
/**
 * Patch to update paragraph alignment.
 */
export declare function alignPatch(el: PptxElement, align: TextAdvancedState['align']): Partial<PptxElement>;
/**
 * Patch to update vertical anchor.
 */
export declare function vAlignPatch(el: PptxElement, vAlign: TextAdvancedState['vAlign']): Partial<PptxElement>;
/**
 * Patch to update text direction.
 */
export declare function textDirectionPatch(el: PptxElement, textDirection: TextAdvancedState['textDirection']): Partial<PptxElement>;
/** Available text-wrap options (`a:bodyPr/@wrap`). */
export declare const TEXT_WRAP_OPTIONS: Array<[NonNullable<TextStyle['textWrap']>, string]>;
/**
 * Available autofit-mode options. Per this codebase's {@link TextStyle.autoFitMode}
 * mapping: `'shrink'` is `a:spAutoFit` (resize the shape to fit the text) and
 * `'normal'` is `a:normAutofit` (shrink the text on overflow).
 */
export declare const AUTOFIT_MODE_OPTIONS: Array<[NonNullable<TextStyle['autoFitMode']>, string]>;
/** Read the effective text-wrap mode, defaulting to `'square'` (wrap on). */
export declare function textWrapOf(el: PptxElement): NonNullable<TextStyle['textWrap']>;
/** Read the effective autofit mode, defaulting to `'none'`. */
export declare function autoFitModeOf(el: PptxElement): NonNullable<TextStyle['autoFitMode']>;
/** Patch to update the text-wrap mode, preserving the rest of `textStyle`. */
export declare function textWrapPatch(el: PptxElement, wrap: NonNullable<TextStyle['textWrap']>): Partial<PptxElement>;
/** Patch to update the autofit mode, preserving the rest of `textStyle`. */
export declare function autoFitModePatch(el: PptxElement, mode: NonNullable<TextStyle['autoFitMode']>): Partial<PptxElement>;
//# sourceMappingURL=text-advanced.d.ts.map