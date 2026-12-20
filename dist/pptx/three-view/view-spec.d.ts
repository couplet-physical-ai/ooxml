/**
 * Which `<pptx-three-view>` spec (if any) a chart or SmartArt element gets,
 * decided once for every binding.
 *
 * The six public opt-in flags keep their historical meaning: `barChart3D`
 * covers `bar3D`, `lineChart3D` covers `line3D`, `areaChart3D` covers
 * `area3D`, `pieChart3D` covers `pie3D`, `surfaceChart3D` covers `surface`,
 * and `smartArt3D` covers every SmartArt graphic. A plain 2D chart never
 * picks up its 3D sibling: the flags gate on the RAW `c:chartType`.
 *
 * The chart half is `view-spec-chart.ts`: a SmartArt graphic's spec does not load the chart
 * renderer. Specs are memoised per element object, so a binding that re-renders with
 * the same element hands the element the same spec object and the view never
 * remounts; a new element object (the data changed) yields a new spec.
 *
 * @module three-view/view-spec
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { Rendering3DFlags } from '../render/options/viewer-options-apply.js';
import type { ThreeViewSpec } from './types.js';
/** The five chart flags of {@link Rendering3DFlags}. */
export type Chart3DFlags = Pick<Rendering3DFlags, 'barChart3D' | 'lineChart3D' | 'areaChart3D' | 'pieChart3D' | 'surfaceChart3D'>;
/** Whether the host opted this raw `c:chartType` into the 3D view. */
export declare function isChart3DViewEnabled(flags: Partial<Chart3DFlags> | null | undefined, chartType: string | undefined): boolean;
/**
 * Whether two versions of an element differ only in position. An editor
 * move patches `x`/`y` into a fresh element object on every pointer move;
 * without this the spec (keyed by object) changed each time and the view
 * rebuilt its whole scene mid-drag.
 */
export declare function differsOnlyInPosition(a: PptxElement, b: PptxElement): boolean;
export declare function memoised(element: PptxElement, byObject: WeakMap<PptxElement, ThreeViewSpec | null>, byId: Map<string, {
    element: PptxElement;
    view: ThreeViewSpec | null;
}>, build: () => ThreeViewSpec | null): ThreeViewSpec | null;
/** The (memoised) SmartArt spec for an element; `null` when it has nothing to draw. */
export declare function smartArtThreeViewSpec(element: PptxElement): ThreeViewSpec | null;
/**
 * The spec a SmartArt element's `<pptx-three-view>` gets, or `null` for the
 * plain 2D path (`smartArt3D` off, or nothing to draw).
 */
export declare function resolveSmartArtThreeViewSpec(element: PptxElement, smartArt3D: boolean | null | undefined): ThreeViewSpec | null;
//# sourceMappingURL=view-spec.d.ts.map