import type { InkStrokeAnimationStyle, InkStrokeView } from '../../index.js';
/**
 * Build one already-decided stroke's SVG node: tilt-driven nib ellipses, then
 * pressure circles, then a plain constant-width path (the same priority order
 * `InkStrokeView` documents). Shared by `ink.ts` (Draw-tab `InkPptxElement`)
 * and `contentpart.ts` (loaded `p:contentPart`), which used to each hand-roll
 * this exact branch.
 */
export declare function buildStrokeSvg(doc: Document, view: InkStrokeView, replay: InkStrokeAnimationStyle | undefined): SVGElement;
//# sourceMappingURL=ink-stroke-svg.d.ts.map