/**
 * The inspector's slide Background card fields (PowerPoint's Format
 * Background > Fill: the solid colour and Hide background graphics), as field
 * descriptors every binding draws with its one generic renderer.
 *
 * The descriptors read the active `PptxSlide` and write a `Partial<PptxSlide>`
 * the binding applies through its usual slide route. A solid colour replaces
 * the slide's picture, gradient and pattern background, as picking a solid
 * fill in PowerPoint does. The picture chooser and the Clear Background action
 * (`slideBackgroundClearState`) stay native templates beside them.
 *
 * @module render/inspector/slide-background-fields
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type SlideBackgroundTarget = PptxSlide | undefined;
export type SlideBackgroundSection = InspectorSectionDescriptor<SlideBackgroundTarget, Partial<PptxSlide>>;
/** The solid colour and Hide background graphics (untitled: the card heads them). */
export declare const SLIDE_BACKGROUND_SECTION: SlideBackgroundSection;
/** The card's fields as a section list, what a generic renderer takes. */
export declare const SLIDE_BACKGROUND_SECTIONS: readonly SlideBackgroundSection[];
//# sourceMappingURL=slide-background-fields.d.ts.map