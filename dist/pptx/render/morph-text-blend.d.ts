/**
 * Which carried-text pairs (see `morph-text-frame`) the overlay should paint as
 * an additive cross-dissolve group.
 *
 * Once both halves of a restyled text are laid glyph over glyph, stacking them
 * with ordinary source-over blending dims every glyph they share: at the middle
 * of the dissolve the ink reaches only `1 - t + t^2` = 0.75 of full strength
 * (see `morph-crossfade-group`). Measured on a 32 pt white line changing
 * Calibri -> Arial: PowerPoint 16 keeps the brightest stroke at 255 for every
 * frame, while the stacked halves dipped to 193 mid-morph. A crossfade group
 * sums the two halves instead, which is PowerPoint's blend.
 *
 * PowerPoint keeps that blend when something stacked ABOVE the text crosses
 * its path. Measured (`CreateVideo`, 720p) on a 36 pt line changing Calibri ->
 * Arial while it slides under an opaque grey bar the slide stacks above it:
 * the bar covers the text on every frame, and the text left uncovered keeps
 * its brightest stroke at 255 (its 99th percentile too) through the whole
 * dissolve, where the stacked halves dipped to 205.
 *
 * A group is ranked at its incoming half's layer in the overlay's one stack
 * (`morph-overlay-stack`), where the pair's ghost was already painted, so
 * lifting a pair only changes what covers its INCOMING half: that half leaves
 * the live stage, under the whole overlay, for the pair's own layer. Whatever
 * the incoming slide stacks above the pair and paints in the overlay already
 * stays above it. What it paints only on the live stage would end up below
 * it, so each such shape that crosses the pair's path rises into the overlay
 * with it (and, in turn, whatever crosses that shape's path); when one cannot
 * rise, the pair stays where it was.
 *
 * @module render/morph-text-blend
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphBox } from './morph-overlay-order.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphPair } from './morph-types.js';
/** What decides whether a shape crossing a lifted pair can rise with it. */
export interface MorphLiftContext {
    /** The outgoing slide, flattened, in document order. */
    outgoing: readonly PptxElement[];
    /** The incoming slide, flattened, in document order. */
    incoming: readonly PptxElement[];
    /** The matched pairs. */
    pairs: readonly MorphPair[];
    /** Outgoing ids the overlay paints. */
    ghostIds: ReadonlySet<string>;
    /** Incoming ids the overlay already paints (lifted, or carried by copies). */
    overlaid: ReadonlySet<string>;
    /** Whether an incoming element has an animation the overlay can run instead. */
    animated: (id: string) => boolean;
}
/**
 * The incoming ids that have to rise into the overlay so a pair lifted over
 * `box` keeps everything the incoming slide stacks above it on top, or
 * `undefined` when one of them cannot.
 *
 * @param context - The slides, pairs and what the overlay already paints.
 * @param box - The ground the lifted pair travels over.
 * @param from - The pair's outgoing half.
 * @param to - The pair's incoming half.
 */
export declare function resolveMorphLiftCrossers(context: MorphLiftContext, box: MorphBox, from: PptxElement, to: PptxElement): Set<string> | undefined;
/**
 * Incoming ids of the carried-text pairs to lift into a crossfade group, plus
 * the ids of the shapes that rise into the overlay with them.
 *
 * @param context - The slides, pairs and what the overlay already paints.
 * @param dissolvingInIds - Incoming ids whose half fades in over its ghost.
 * @param measure - Text measurement, as for `resolveMorphTextAlignment`.
 */
export declare function resolveMorphTextBlendLifts(context: MorphLiftContext, dissolvingInIds: ReadonlySet<string>, measure?: MorphTextMeasure): Set<string>;
//# sourceMappingURL=morph-text-blend.d.ts.map