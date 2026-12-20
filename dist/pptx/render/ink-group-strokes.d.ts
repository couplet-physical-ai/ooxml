/**
 * Framework-neutral view model for a Draw-tab `InkPptxElement`'s own strokes.
 *
 * Mirrors `content-part-strokes.ts` (the same decision for a loaded
 * `p:contentPart`), but reads an `InkPptxElement`'s parallel per-path arrays
 * (`inkPaths`/`inkColors`/`inkWidths`/`inkOpacities`/`inkPointPressures`/
 * `inkPointTiltX`/`inkPointTiltY`) instead of a `ContentPartInkStroke[]`.
 *
 * Every binding used to hand-roll this exact pressure-circle decision (with
 * two subtly different legacy-fallback conditions: `inkWidths.length > 1` in
 * React/Angular vs. the more correct `inkWidths.length > el.inkPaths.length`
 * in Vue/Svelte/vanilla, since a per-PATH widths array of length 2 on a
 * 3-path stroke is not per-POINT legacy data), and none of them rendered a
 * tilt-driven calligraphic nib for this element type at all (only the loaded
 * `contentPart` path had it). One decision function closes both gaps for all
 * five bindings at once.
 *
 * @module render/ink-group-strokes
 */
import type { InkPptxElement } from 'ooxml-core/pptx';
import type { InkStrokeView } from './ink-stroke-view.js';
/** One rendered ink-group stroke, keyed for list rendering. */
export interface InkGroupStrokeView extends InkStrokeView {
    key: string;
}
/** Per-binding fallback defaults for an ink path missing a colour/width entry. */
export interface InkGroupStrokeDefaults {
    color: string;
    width: number;
}
/** SVG `viewBox` for the ink element's bounding box (min 1x1). */
export declare function inkGroupViewBox(element: InkPptxElement): string;
/** Project an `InkPptxElement`'s parallel arrays into per-stroke view models. */
export declare function buildInkGroupStrokes(element: InkPptxElement, defaults: InkGroupStrokeDefaults): InkGroupStrokeView[];
//# sourceMappingURL=ink-group-strokes.d.ts.map