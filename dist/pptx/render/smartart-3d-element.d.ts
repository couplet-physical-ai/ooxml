/**
 * Build the {@link SmartArt3DModel} for a SmartArt element: the one place
 * every binding (and `<pptx-three-view>`) turns an element into its 3D scene
 * input, instead of each binding repeating the layout-resolution steps.
 *
 * @module smartart-3d-element
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { SmartArt3DModel } from './smartart-3d-types.js';
/** Options for {@link buildSmartArt3DSpecForElement}. */
export interface SmartArt3DElementOptions {
    /**
     * Opt into the non-PowerPoint "spatial" arrangements (cycle carousel,
     * receding hierarchy). Off by default: the default 3D view matches what
     * PowerPoint draws for the diagram's quick style.
     */
    spatial?: boolean;
}
/** The 3D model for a SmartArt element, or `null` when it has nothing to draw. */
export declare function buildSmartArt3DSpecForElement(element: PptxElement, options?: SmartArt3DElementOptions): SmartArt3DModel | null;
//# sourceMappingURL=smartart-3d-element.d.ts.map