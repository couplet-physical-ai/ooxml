/**
 * Stitch a gradient/pattern text fill (`background-clip: text`, see
 * `text-fill.ts`) into ONE continuous fill across every consecutive run that
 * shares the identical gradient/pattern, instead of each run repainting the
 * same 0%-100% fill inside its own (narrower) box.
 *
 * `splitStyledRun` (`text-run-spacing.ts`) already keeps a single gradient RUN
 * from being fragmented into per-word pieces, which fixes the fill restarting
 * INSIDE one run. It cannot fix two authored SIBLING runs that both carry the
 * identical gradient (`p(r('GRADIENT ', grad) + r('SPANS RUNS', grad))`,
 * verified against PowerPoint through COM: it paints "GRADIENT SPANS RUNS" as
 * one uninterrupted fill, not two): each run is still its own inline box, and
 * `background-clip: text` still scopes to that box alone. Sizing the
 * `background` to the group's total measured width and offsetting each run's
 * `background-position` by its own position within that width paints the
 * identical CSS gradient/pattern image once, sliced across the group.
 */
import type { RunStyle } from './text-run-style.js';
/** The minimal shape this needs from a rendered run (structurally a `BuiltRun`). */
export interface GradientSpanRun {
    text: string;
    style: RunStyle;
}
/**
 * Mutate `runs` in place: every maximal group of consecutive entries whose
 * `style.background` is the SAME gradient/pattern text-fill string gets a
 * `backgroundSize` equal to the group's total measured width and a
 * `backgroundPosition` offset by its own cumulative position in the group.
 *
 * A group of one (a plain run, or an isolated gradient run with plain
 * neighbours) is left untouched - the default `background-size`/
 * `background-position` already paint exactly that run's own box, which is
 * the correct, unchanged behaviour.
 *
 * Measuring returns `0` outside a DOM (no `document`), in which case the
 * group is left as authored rather than dividing by a zero total.
 */
export declare function stitchContinuousGradientFill(runs: readonly GradientSpanRun[]): void;
//# sourceMappingURL=text-run-gradient-span.d.ts.map