/**
 * The style patch that grows a lower box under its abutting upper box (see
 * `abutting-edge-bleed.ts` for why). A binding merges it LAST over the
 * element's own container + fill style; it is empty unless the element has a
 * bleed and that style paints the fill as the box's own background.
 *
 * The box grows by {@link ABUTTING_EDGE_BLEED_PX} on each grown side. A plain
 * `background-color` simply fills the larger box. A `background-image` (a
 * gradient) keeps its authored size and position, and each grown side gets
 * one more layer under it: the fill's colour along that edge (or, for a fill
 * that runs along the edge, the fill image itself) reaching one pixel into
 * the authored box, so the boundary pixel is covered by a single primitive.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { AbuttingEdgeBleed } from './abutting-edge-bleed.js';
import type { CssStyleMap } from './element-style-transform.js';
/**
 * The patch for `element` with `bleed`, given the style the binding has built
 * for its box (`painted`: camelCase or kebab-case keys, numbers or CSS
 * strings). The patch writes a background key in the spelling `painted` uses,
 * so it replaces the binding's own value instead of sitting beside it.
 */
export declare function abuttingEdgeBleedStyle(element: PptxElement, bleed: AbuttingEdgeBleed | undefined, painted: Readonly<Record<string, unknown>>): CssStyleMap;
//# sourceMappingURL=abutting-edge-bleed-style.d.ts.map