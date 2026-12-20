/**
 * The leaves a live colour drag writes, and how they are put back (see `live-color-input.ts`).
 *
 * A colour patch writes whole top-level entries (`{ shapeStyle: { ...style, fillColor } }`),
 * but the drag owns only the leaves inside them that changed. Those are found by a structural
 * diff of plain objects and arrays, each remembered with the value it had before the drag,
 * and put back onto the target as it is at that moment, so everything else in the same entry
 * keeps whatever it holds now. When a preview creates an object the target did not have (a
 * text colour on an element with no `textStyle`), the drag owns the entries it put inside, not
 * the object: putting it back removes those, and the object itself only if nothing else went
 * into it since.
 *
 * @module render/live-color-leaves
 */
type LiveColorPath = readonly string[];
/** One leaf a drag's previews wrote, with what the target held there before the first one. */
export interface LiveColorLeaf {
    readonly path: LiveColorPath;
    readonly present: boolean;
    readonly value: unknown;
    /** An object the previews created: it goes again once putting the drag back leaves it empty. */
    readonly created?: boolean;
}
/** Note every leaf `patch` writes on `value` that the drag has not written yet. */
export declare function recordLiveColorLeaves(leaves: Map<string, LiveColorLeaf>, value: unknown, patch: object): void;
/**
 * The patch that puts every leaf a drag wrote back to what it was before the drag, rebased on
 * `value` (the target now): the top-level entries it names are `value`'s own, with only those
 * leaves changed. An object the drag created goes again if that leaves it empty; a top-level
 * entry the target did not have comes back as `undefined`.
 */
export declare function liveColorRevertPatch<P extends object>(value: unknown, leaves: Iterable<LiveColorLeaf>): P;
export {};
