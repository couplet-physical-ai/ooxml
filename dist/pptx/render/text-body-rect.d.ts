/**
 * `text-body-rect`: the geometry's TEXT RECTANGLE (`a:rect`), as body padding.
 *
 * Every preset geometry, and every `a:custGeom`, may declare an `a:rect`: the
 * inscribed rectangle PowerPoint lays text out in. A chevron's text sits between
 * its two arrow points, a `homePlate`'s stops short of its nose, an action
 * button's is inset from its bevel. The core evaluator has always computed it
 * (`evaluatePresetShape(...).textRect`) and `a:custGeom`'s has always been
 * parsed (`customGeometryTextRect`), but NOTHING read either one: a grep for
 * `.textRect` across all five bindings found only unrelated
 * `getBoundingClientRect` locals. Text in a chevron, callout, arrow or wedge was
 * therefore laid out against the full bounding box and spilled over the
 * geometry, in every binding equally.
 *
 * This module turns the evaluator's output into a framework-neutral padding
 * quadruple that `buildTextBlockStyle` adds to the `a:bodyPr` insets (which, per
 * the spec, apply INSIDE the text rectangle, so the two add). That single seam
 * reaches react, vue, angular, svelte and vanilla at once.
 *
 * It applies the rectangle only for the presets PowerPoint itself has confirmed
 * (see {@link VERIFIED_TEXT_RECT_PRESETS}): the table's `rect` entries had never
 * been read by anything, and measuring PowerPoint showed most of them are wrong.
 *
 * @module render/text-body-rect
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Extra padding, in px, contributed by the geometry's text rectangle. */
export interface TextBodyRectPadding {
    left: number;
    top: number;
    right: number;
    bottom: number;
}
/**
 * Resolve the padding an element's geometry text rectangle contributes.
 *
 * Returns zeroes (never `undefined`) so a caller can add the four values
 * unconditionally. Zeroes are returned for a plain rectangle, for a shape with
 * no geometry, and for any rectangle the guards above reject.
 *
 * @param element The element whose text body is being laid out.
 * @returns Extra px padding on each edge, from the geometry's `a:rect`.
 */
export declare function resolveTextBodyRectPadding(element: PptxElement): TextBodyRectPadding;
//# sourceMappingURL=text-body-rect.d.ts.map