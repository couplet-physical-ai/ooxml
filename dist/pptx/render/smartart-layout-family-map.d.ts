/**
 * SmartArt layout engine  -  named-layout / resolved-type -> LayoutFamily maps.
 *
 * Split out of `smartart-layout-helpers` (which was pushing past the 300-LOC
 * ceiling) and re-exported from it, so every existing import site is unchanged.
 * Pure data + one pure selector; no framework code.
 */
import type { PptxSmartArtNode, SmartArtLayout, SmartArtLayoutType } from 'ooxml-core/pptx';
import type { LayoutFamily } from './smartart-layout-types.js';
/** Canonical mapping of SmartArt named layouts → LayoutFamily. */
export declare const LAYOUT_FAMILY_MAP: Partial<Record<SmartArtLayout, LayoutFamily>>;
/**
 * Determine which layout family to render.
 *
 * Priority:
 * 1. Named layout preset (`layout` field)
 * 2. `resolvedLayoutType` string from the core parser
 * 3. Heuristic: nodes with children → hierarchy; otherwise list
 */
export declare function resolveLayoutFamily(nodes: PptxSmartArtNode[], resolvedLayoutType?: SmartArtLayoutType, layout?: SmartArtLayout): LayoutFamily;
//# sourceMappingURL=smartart-layout-family-map.d.ts.map