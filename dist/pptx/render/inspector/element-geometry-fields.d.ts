/**
 * The element Size & Position fields of the inspector: X, Y, width, height
 * and rotation, as one untitled section of field descriptors every binding
 * draws with its one generic renderer (the lock toggle beside them stays per
 * binding).
 *
 * The descriptors read the element's frame (in the editor's px units) and
 * produce a geometry patch, which a binding routes through its own geometry
 * commit (an element patch, or the vanilla binding's `setGeometry`).
 *
 * @module render/inspector/element-geometry-fields
 */
import type { PptxElement, SummaryZoomTarget, ZoomPptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
/** The frame the Size & Position fields read. */
export type ElementGeometryTarget = Pick<PptxElement, 'x' | 'y' | 'width' | 'height'> & {
    rotation?: number | undefined;
    type?: PptxElement['type'] | undefined;
    zoomType?: ZoomPptxElement['zoomType'] | undefined;
    returnToParent?: boolean | undefined;
    zoomShowBackground?: boolean | undefined;
    transitionDurationMs?: number | undefined;
    summaryTargets?: SummaryZoomTarget[] | undefined;
};
/** The patch a Size & Position field produces. */
export type ElementGeometryPatch = Partial<Pick<ElementGeometryTarget, 'x' | 'y' | 'width' | 'height' | 'rotation' | 'returnToParent' | 'zoomShowBackground' | 'transitionDurationMs' | 'summaryTargets'> & Pick<ZoomPptxElement, 'zoomImageType' | 'imagePath' | 'imageData'>>;
export type ElementGeometrySection = InspectorSectionDescriptor<ElementGeometryTarget, ElementGeometryPatch>;
/** Smallest width or height the fields accept, in px. */
export declare const MIN_ELEMENT_SIZE = 1;
/** The Size & Position section (no title: each pane heads it with its lock toggle). */
export declare const ELEMENT_GEOMETRY_SECTION: ElementGeometrySection;
/** The Size & Position fields as a section list, what a generic renderer takes. */
export declare const ELEMENT_GEOMETRY_SECTIONS: readonly ElementGeometrySection[];
export declare const ZOOM_OPTIONS_SECTION: ElementGeometrySection;
/** Playback and appearance settings for a Slide Zoom, Section Zoom or individual Summary tile. */
export declare function sizePositionSections(element: ElementGeometryTarget | undefined): readonly ElementGeometrySection[];
//# sourceMappingURL=element-geometry-fields.d.ts.map