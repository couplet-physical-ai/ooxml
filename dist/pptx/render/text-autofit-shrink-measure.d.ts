/**
 * DOM half of `a:normAutofit` live shrink: measuring how tall the body would
 * render at a candidate {@link NormAutofitStep}, and the one composed call
 * every binding's inline-text-editor commit handler makes.
 *
 * See `text-autofit-shrink.ts` for the pure decision this measurement feeds.
 *
 * @module render/text-autofit-shrink-measure
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { NormAutofitShrinkResult, NormAutofitStep } from './text-autofit-shrink.js';
/**
 * Measure the natural content height (px, insets/padding included, matching
 * `measureAutoFitContentHeightPx`'s convention) that `editorEl` would render
 * at `step`, relative to the `baseline` step already baked into its current
 * rendering (i.e. whatever `autoFitFontScale`/`autoFitLineSpacingReduction`
 * the element carried before this edit).
 */
export declare function measureNormAutofitStepHeightPx(editorEl: HTMLElement, widthPx: number, baseline: NormAutofitStep, step: NormAutofitStep): number;
/**
 * The one call every binding's inline-text-editor commit handler makes for
 * `normAutofit`: build the DOM-measuring callback and hand it to the shared
 * decision, exactly the way `resolveInlineEditAutoFitHeight` composes
 * `spAutoFit`'s measurement and decision.
 *
 * Clones and snapshots computed font sizes once across all candidate steps
 * instead of cloning and re-querying computed styles on every step.
 */
export declare function resolveInlineEditNormAutofitShrink(textStyle: TextStyle | undefined, boxHeightPx: number, editorEl: HTMLElement | null): NormAutofitShrinkResult;
//# sourceMappingURL=text-autofit-shrink-measure.d.ts.map