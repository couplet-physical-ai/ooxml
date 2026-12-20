import type { PptxElement } from 'ooxml-core/pptx';
import type { CssStyleMap } from '../index.js';
/**
 * Fill / stroke / effects / 3D / corner geometry for shape-like elements.
 * Returns an empty map when the element carries no shape styling. Mirrors the
 * Vue binding's `getShapeFillStrokeStyle` cascade.
 */
export declare function getShapeFillStrokeStyle(el: PptxElement, animatesFill?: boolean, animatesStroke?: boolean): CssStyleMap;
/**
 * Text block style (flex column, body insets, font, alignment, writing mode).
 *
 * A thin adapter over the shared {@link buildTextBlockStyle}, which React
 * renders from too. This used to be a hand-ported copy of React's builder, and
 * the copy had silently lost `a:normAutofit` (a shrink-to-fit title painted 43%
 * too large), `a:bodyPr/@wrap="none"` (a no-wrap line wrapped to three), the
 * default font declaration, the italic padding nudge and the body
 * margin/indent pair. `pxLengths` is required because these maps are written
 * straight onto `element.style`, where a bare number is not a length.
 *
 * Also folds in the text body's 3D scene (`a:bodyPr/a:scene3d` -> CSS
 * `perspective` + `rotate` transform), mirroring React/Vue/Angular's
 * `ElementBody`. The scene transform is COMPOSED with any existing text-block
 * transform rather than clobbering it; a no-op for the common no-scene3d case.
 */
export declare function getTextBlockStyle(el: PptxElement): CssStyleMap;
//# sourceMappingURL=element-styles.d.ts.map