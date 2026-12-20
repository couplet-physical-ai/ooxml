import type { MorphCrossfadeGroup } from './morph-crossfade-group.js';
/**
 * Move a grouped pair's dissolve off the two elements and onto their wrappers.
 *
 * A pair that dissolves where it stands does not move, so the journey keyframes
 * it was given are `translate(0, 0) scale(1, 1) rotate(0deg)` at both ends. They
 * animate nothing and cost a compositing layer, whose raster the browser snaps
 * to whole device pixels - the wording is then painted a fraction of a pixel
 * from where the live stage paints it and twitches as the overlay comes and
 * goes. Dropping them and running only the fade, on the slide-sized wrapper the
 * binding puts each half in, measured pixel-identical to the settled slide
 * (issue #161; the same reasoning already governs an inert pair's ghost).
 *
 * A pair that MOVES keeps everything on the element: it needs the journey, and
 * a travelling shape cannot be seen to snap.
 */
export declare function liftCrossfadeToWrapper(group: MorphCrossfadeGroup, animations: readonly {
    elementId: string;
    animation: string;
    keyframes: string;
    target?: string;
}[], outgoingAnimations: Map<string, string>, overlayIncomingAnimations: Map<string, string>): MorphCrossfadeGroup;
//# sourceMappingURL=morph-plan-crossfade.d.ts.map