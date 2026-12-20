/**
 * Assemble the overlay of a plan: hand the lifted arrivals and the piece copies
 * their animations, group the cross-dissolving pairs, and stack everything the
 * overlay paints back to front (see {@link MorphTransitionPlan.overlayStack}).
 *
 * @module render/morph-plan-overlay
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphCrossfadeGroup } from './morph-crossfade-group.js';
import type { MorphOverlayLayer } from './morph-overlay-layers.js';
import type { MorphOverlayStackEntry } from './morph-overlay-stack.js';
import type { MorphGeneratedAnimations } from './morph-plan-channels.js';
import type { MorphTextPiecePlan } from './morph-text-piece-plan.js';
import type { MorphPair } from './morph-types.js';
/** The maps {@link settleMorphLifts} reads and edits in place. */
export interface MorphSettleInput {
    readonly durationMs: number;
    readonly lifted: ReadonlySet<string>;
    readonly pieces: MorphTextPiecePlan;
    readonly pieceFromIds: ReadonlySet<string>;
    readonly pieceToIds: ReadonlySet<string>;
    readonly incomingAnimations: Map<string, string>;
    readonly outgoingAnimations: Map<string, string>;
    readonly outlineAnimations: Map<string, string>;
    readonly outlineStrandAnimations: Map<string, string[]>;
    readonly customGeometryAnimations: Map<string, string>;
    /** The plan's keyframes; the hold and the pieces' blocks are appended. */
    readonly keyframes: string[];
}
/**
 * Move each lifted arrival's animation to the overlay and hold its stage copy
 * invisible; hold the piece pairs' stage copies too and drop the animations of
 * the ghosts and outlines the pieces replace.
 *
 * @returns The animations of the copies the overlay paints above the ghosts.
 */
export declare function settleMorphLifts(input: MorphSettleInput): Map<string, string>;
/** Everything {@link assembleMorphOverlay} reads. */
export interface MorphOverlayInput {
    readonly animations: MorphGeneratedAnimations;
    readonly pairs: readonly MorphPair[];
    readonly wholePairs: readonly MorphPair[];
    readonly ghostIds: ReadonlySet<string>;
    readonly ghostElements: readonly PptxElement[];
    readonly flattenedOutgoing: readonly PptxElement[];
    readonly flattenedIncoming: readonly PptxElement[];
    readonly pieces: MorphTextPiecePlan;
    readonly outgoingAnimations: Map<string, string>;
    /** Edited in place: the pieces' incoming animations join it. */
    readonly overlayIncomingAnimations: Map<string, string>;
}
/** What the overlay paints and in which order. */
export interface MorphOverlay {
    crossfadeGroups: MorphCrossfadeGroup[];
    outgoingElements: PptxElement[];
    overlayIncomingElements: PptxElement[];
    overlayLayers: MorphOverlayLayer[];
    overlayStack: MorphOverlayStackEntry[];
}
/** Group, filter and stack the overlay's contents. */
export declare function assembleMorphOverlay(input: MorphOverlayInput): MorphOverlay;
//# sourceMappingURL=morph-plan-overlay.d.ts.map