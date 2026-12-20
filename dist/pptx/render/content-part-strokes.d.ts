/**
 * Framework-neutral view model for `p:contentPart` ink.
 *
 * Every binding paints the same thing from the same data: one SVG per content
 * part, sized to the element box, holding a constant-width `<path>` per
 * stroke, a run of pressure `<circle>`s, or (when the source declared a pen-
 * tilt channel) a run of tilt-driven `<ellipse>` nib marks. This module is
 * the single decision function for that; a binding only maps the returned
 * descriptors onto its own template.
 *
 * It was lifted out of `packages/svelte/src/viewer/render/contentpart-view.ts`
 * when Vue and Angular needed the same logic. Before that, three of the five
 * bindings each had their own copy and Vue and Angular had none at all, so a
 * real inked slide fell through to their "unsupported element" placeholder.
 *
 * @module render/content-part-strokes
 */
import type { ContentPartPptxElement } from 'ooxml-core/pptx';
import type { InkStrokeView } from './ink-stroke-view.js';
/** One rendered content-part ink stroke: a constant-width path, pressure circles, or tilt nib marks. */
export interface ContentPartStrokeView extends InkStrokeView {
    key: string;
}
/** SVG `viewBox` for the content-part element's bounding box (min 1x1). */
export declare function contentPartViewBox(element: ContentPartPptxElement): string;
/** Project the element's ink strokes into per-stroke view models. */
export declare function buildContentPartStrokes(element: ContentPartPptxElement): ContentPartStrokeView[];
//# sourceMappingURL=content-part-strokes.d.ts.map