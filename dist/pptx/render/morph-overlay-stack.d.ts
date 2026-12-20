/**
 * One back-to-front order for EVERYTHING a morph's transition overlay paints:
 * the runs of ghosts and lifted arrivals (`morph-overlay-layers`) and the
 * cross-dissolving pairs whose two halves are painted together
 * (`morph-crossfade-group`).
 *
 * Crossfade groups used to be painted above every run. That is only right
 * while nothing the overlay paints belongs above a dissolving pair, and issue
 * #141's slides 6 to 7 break it: three columns of "L"s change font (so each
 * column dissolves) while they slide under the top and bottom picture bands,
 * which the incoming slide stacks above them. Painted over every run, the
 * columns showed across both bands for the whole morph and vanished from
 * them in one frame when the overlay came down. Ranking a group at its
 * incoming shape's layer, like any other arrival, keeps the bands on top.
 *
 * A binding never sorts anything itself: it reads the z-slots from
 * {@link morphOverlayStackSlots} (one per run) or
 * {@link morphOverlayElementSlots} (one per painted element) and puts each on
 * its layer, group or element.
 *
 * @module render/morph-overlay-stack
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphCrossfadeGroup } from './morph-crossfade-group.js';
import type { MorphOverlayLayer } from './morph-overlay-layers.js';
import type { MorphPair } from './morph-types.js';
/** One entry of the overlay's back-to-front stack. */
export interface MorphOverlayStackEntry {
    /** `'layer'` indexes `overlayLayers`; `'crossfade'` indexes `crossfadeGroups`. */
    readonly kind: 'layer' | 'crossfade';
    readonly index: number;
}
/** The overlay's runs and the stack that interleaves them with the groups. */
export interface MorphOverlayStack {
    /** Runs of consecutive same-slide shapes, split wherever a group falls inside one. */
    readonly layers: MorphOverlayLayer[];
    /** Every run and group, back to front. */
    readonly stack: MorphOverlayStackEntry[];
}
/** The part of a morph plan the slot helpers read. */
export interface MorphOverlayStackSource {
    readonly overlayLayers?: readonly MorphOverlayLayer[];
    readonly crossfadeGroups?: readonly unknown[];
    readonly overlayStack?: readonly MorphOverlayStackEntry[];
}
/**
 * Rank the runs' shapes and the crossfade groups in one order anchored to the
 * incoming slide (see `buildMorphIncomingAnchoredOrder`), then cut the shapes
 * into runs at every change of slide and at every group.
 *
 * A group ranks at its INCOMING half's layer, which is where the pair rests
 * once the overlay comes down. On a tie (a ghost and its own lifted
 * counterpart) the outgoing side is painted first, as `resolveMorphOverlayLayers`
 * does.
 *
 * @param ghosts - The outgoing elements the overlay paints outside groups.
 * @param lifted - The incoming elements the overlay paints outside groups.
 * @param groups - The crossfade groups, in the plan's order.
 * @param outgoing - The outgoing slide's elements, flattened, in document order.
 * @param incoming - The incoming slide's elements, flattened, in document order.
 * @param pairs - The matched pairs.
 * @param aliases - Painted copies (id -> the element they copy) that rank as
 *   the element they copy (see `morph-text-piece-plan`).
 * @returns The runs and the stack, back to front.
 */
export declare function resolveMorphOverlayStack(ghosts: readonly PptxElement[], lifted: readonly PptxElement[], groups: readonly MorphCrossfadeGroup[], outgoing: readonly PptxElement[], incoming: readonly PptxElement[], pairs: readonly MorphPair[], aliases?: ReadonlyMap<string, string>): MorphOverlayStack;
/**
 * Back-to-front slots for a binding that paints each RUN as one layer:
 * `layers[i]` for `overlayLayers[i]`, `groups[j]` for `crossfadeGroups[j]`.
 * Add the binding's own base z-index to each.
 */
export declare function morphOverlayStackSlots(plan: MorphOverlayStackSource): {
    layers: number[];
    groups: number[];
};
/**
 * Back-to-front slots for a binding that gives every painted ELEMENT its own
 * z-index: each run's shapes take consecutive slots, and each group one slot
 * of its own.
 */
export declare function morphOverlayElementSlots(plan: MorphOverlayStackSource): {
    elements: Map<string, number>;
    groups: number[];
};
//# sourceMappingURL=morph-overlay-stack.d.ts.map