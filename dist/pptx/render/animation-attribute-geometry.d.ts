/**
 * Resolve `ppt_x`/`ppt_y`/`ppt_w`/`ppt_h` geometry formulas (a `p:anim`
 * targeting one of those four attributes, see `animation-ppt-formula.ts`)
 * into CSS-ready transform deltas/ratios, WITHOUT knowing the animated
 * shape's real rendered box.
 *
 * Split out of `animation-attribute-transform.ts` to keep that file under the
 * repo's 300-LOC guideline; see `animation-ppt-formula-ground-truth.md` for
 * the real-PowerPoint samples this logic was derived from.
 *
 * @module render/animation-attribute-geometry
 */
import type { PptxAttributeAnimation } from 'ooxml-core/pptx';
import type { AnimationElementBox } from './animation-render-context.js';
export type GeometryKind = 'scaleX' | 'scaleY' | 'translateX' | 'translateY';
/**
 * Resolve one geometry-formula stop (a `ppt_x`/`ppt_y`/`ppt_w`/`ppt_h`
 * ABSOLUTE value, e.g. `#ppt_x+.4`, `#ppt_w*.05`, a bare `0`) into a
 * transform-ready number.
 *
 * With the shape's real rendered `box` (see
 * {@link resolveGeometryFormulaWithBox}), the formula is evaluated directly
 * against its actual geometry, so a cross-axis reference (Grow And Turn's
 * `-#ppt_w/2` on a `ppt_x` node) resolves exactly instead of falling back.
 *
 * WITHOUT a box, the trick is to probe the formula at three values of its
 * OWN axis variable (0, 1, 2) with every other variable held at 0. If the
 * three probes are not consistent with an affine (straight-line) function of
 * that axis - or if substituting 1 for any OTHER geometry variable changes
 * the result at all - the formula genuinely needs the shape's real geometry
 * and this resolves to `undefined` rather than guess. Otherwise:
 *  - position (`translateX`/`translateY`): the formula must have slope 1 in
 *    its own axis (PowerPoint always writes "my own position plus/minus a
 *    constant", never a scaled position), and the result is the constant
 *    term - exactly the CSS `translate` delta from the shape's own authored
 *    position.
 *  - size (`scaleX`/`scaleY`): the formula must have NO constant term (a
 *    fixed-fraction addition would need the real size to turn into a ratio),
 *    and the result is the slope - exactly the CSS `scale` ratio.
 */
export declare function resolveGeometryFormula(kind: GeometryKind, formula: string, dollar: number, box?: AnimationElementBox): number | undefined;
/**
 * Resolve a `ppt_x`/`ppt_y`/`ppt_w`/`ppt_h` component's `p:tavLst` (or
 * `from`/`to`/`by`) into `{progress, value}` stops. `box` is the animated
 * shape's real rendered geometry (slide-fraction units), when known; see
 * {@link resolveGeometryFormula}.
 */
export declare function resolveGeometryStops(kind: GeometryKind, component: PptxAttributeAnimation, box?: AnimationElementBox): Array<{
    progress: number;
    value: number;
}> | undefined;
//# sourceMappingURL=animation-attribute-geometry.d.ts.map