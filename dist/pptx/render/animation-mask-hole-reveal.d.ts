/**
 * `animation-mask-hole-reveal`  -  the "In" direction reveal for the Box,
 * Circle, Diamond and Plus entrance effects.
 *
 * COM-verified (PowerPoint `Sequence.AddEffect` with
 * `EffectParameters.Direction = msoAnimDirectionIn`, `CreateVideo` frame
 * capture): "In" is the geometric INVERSE of `animation-mask-reveal`'s
 * `boxOut`/`circleOut`/`diamondOut`/`plusOut` shapes. Instead of a solid
 * shape growing from a point at centre outward, a HOLE shaped like the
 * preset (inscribed touching the element's own edges/edge-midpoints) shrinks
 * from that inscribed size down to nothing, so the element appears to fill
 * in from its own edges/corners inward, like a closing picture frame. Every
 * `PptxAnimationPreset` named `boxIn`/`circleIn`/`diamondIn`/`plusIn`
 * (`presetId` 4/6/8/13, entrance class) previously reused the `xOut` shapes
 * verbatim, which is PowerPoint's `msoAnimDirectionOut` visual, not `In` -
 * the wrong direction for what is, by far, the common case (it is also the
 * direction this project's own writer always authors,
 * the captured `box(in)` tree in core's `animation-behavior-captures.json`).
 *
 * Implemented with `mask-composite: exclude` (boolean XOR) against an
 * always-solid base layer: XORing a solid layer with a shape inverts that
 * shape, exactly the "cut a hole out of a solid" operation needed. `plusIn`
 * unions its two independent bars first (`add`) before excluding the union:
 * sequential exclude of two overlapping shapes would incorrectly re-reveal
 * their overlap, since XOR-ing twice cancels out.
 *
 * @module render/animation-mask-hole-reveal
 */
/** The three single-hole preset shapes (Plus needs its own two-bar builder). */
export type MaskHoleShape = 'box' | 'circle' | 'diamond';
/** Kebab-case declarations for a box/circle/diamond hole reveal (hidden = full hole, shown = no hole). */
export declare function maskHoleDecl(shape: MaskHoleShape, phase: 'hidden' | 'shown'): string;
/** CamelCase inline-style map for a box/circle/diamond hole reveal's HIDDEN state. */
export declare function maskHoleInitialStyle(shape: MaskHoleShape): Record<string, string | number>;
/** Kebab-case declarations for the Plus hole reveal (two bars, unioned then excluded from a solid base). */
export declare function maskPlusHoleDecl(phase: 'hidden' | 'shown'): string;
/** CamelCase inline-style map for the Plus hole reveal's HIDDEN state. */
export declare function maskPlusHoleInitialStyle(): Record<string, string | number>;
//# sourceMappingURL=animation-mask-hole-reveal.d.ts.map