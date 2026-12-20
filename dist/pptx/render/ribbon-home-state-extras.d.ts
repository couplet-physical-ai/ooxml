import type { FontCatalogInput } from './font-catalog.js';
import type { RibbonGalleryContext } from './ribbon-galleries/index.js';
import type { RibbonHomeFamily, RibbonHomeItem, RibbonHomeViewState } from './ribbon-home-spec.js';
/** Home controls whose popover content is a shared gallery: the host supplies the editing context. */
export declare function homeGalleryControls(family: RibbonHomeFamily, context: RibbonGalleryContext, editable: boolean): RibbonHomeViewState['controls'];
/** Merge gallery state into a family's gating (gallery entries add to, never replace, it). */
export declare function withHomeGalleries(base: RibbonHomeViewState['controls'], galleries: RibbonHomeViewState['controls'], editable: boolean): RibbonHomeViewState['controls'];
/** The edit a picked tile of a Home gallery stands for, or undefined for a foreign id. */
export declare function homeGalleryApply(family: RibbonHomeFamily, controlId: string, itemId: string, context: RibbonGalleryContext): import("./ribbon-galleries/index.js").RibbonGalleryApplyResult | null | undefined;
export interface FontPickerHomeInput extends FontCatalogInput {
    enabled: boolean;
    fontFamily: string;
    /** Size in points, as shown. */
    fontSize: string | number;
}
/** Translated, grouped rows of the Font family select; theme faces carry their role. */
export declare function fontFamilyItems(catalog: FontCatalogInput, t: (key: string) => string): RibbonHomeItem[];
/** Font family and size selects: current values and the translated family rows. */
export declare function fontPickerHomeControls(input: FontPickerHomeInput, t: (key: string) => string): RibbonHomeViewState['controls'];
export interface ArrangeShapeHomeInput {
    editable: boolean;
    canGroup: boolean;
    canUngroup: boolean;
    canMerge: boolean;
    canCrop: boolean;
    /** On-canvas crop mode is active (the Crop button is pressed). */
    cropActive: boolean;
    canStrokeWidth: boolean;
    strokeWidth: number;
    /** Host-hidden Merge Shapes and Crop buttons. */
    hideMerge?: boolean;
    hideCrop?: boolean;
}
/** Group, Ungroup, Merge Shapes, Crop and the outline width spinner. */
export declare function arrangeShapeHomeControls(input: ArrangeShapeHomeInput): RibbonHomeViewState['controls'];
/** The second Format Painter pill in Arrange mirrors the Clipboard one. */
export declare function arrangePainterHomeControls(input: {
    editable: boolean;
    active: boolean;
    canFormatPaint: boolean;
    show: boolean;
}): RibbonHomeViewState['controls'];
export type HomeDrawingArrangeCommand = 'forward' | 'backward' | 'front' | 'back';
//# sourceMappingURL=ribbon-home-state-extras.d.ts.map