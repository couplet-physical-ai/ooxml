/**
 * The inspector's Alt Text fields (PowerPoint's Alt Text pane): the
 * description (`p:cNvPr/@descr`) and the title (`p:cNvPr/@title`) of the
 * selected element, as field descriptors every binding draws with its one
 * generic renderer.
 *
 * Which element kinds carry which field is `element-non-visual-description.ts`'s
 * decision: a picture models only a description, every other kind both. The
 * descriptors read a `PptxElement` and write a `Partial<PptxElement>`, so a
 * binding sends a change through its usual element patch route. A text field
 * reports what is typed as it is typed (an empty box clears the text), the
 * way PowerPoint's pane applies alt text while you write.
 *
 * @module render/inspector/element-alt-text-fields
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type ElementAltTextSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
/** The description and title fields (untitled: each pane heads them). */
export declare const ELEMENT_ALT_TEXT_SECTION: ElementAltTextSection;
/** The Alt Text fields as a section list, what a generic renderer takes. */
export declare const ELEMENT_ALT_TEXT_SECTIONS: readonly ElementAltTextSection[];
//# sourceMappingURL=element-alt-text-fields.d.ts.map