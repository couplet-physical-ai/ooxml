/**
 * The inspector's paragraph and character spacing fields (PowerPoint's
 * Paragraph dialog: indentation, spacing, line spacing and direction; the Font
 * dialog's character spacing), as field descriptors every binding draws with
 * its one generic renderer, beside the Text Box section.
 *
 * Like the Text Box descriptors these read the element's `TextStyle` and write
 * a `Partial<TextStyle>` the binding merges with `textStylePatch` (or hands to
 * its text-style update path). Lengths are shown in points, as PowerPoint shows
 * them: the model keeps paragraph spacing, margins and indents in px and
 * character spacing in hundredths of a point (`a:rPr/@spc`).
 *
 * @module render/inspector/paragraph-fields
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type ParagraphFieldsTarget = TextStyle | undefined;
export type ParagraphFieldsSection = InspectorSectionDescriptor<ParagraphFieldsTarget, Partial<TextStyle>>;
/** Indentation, spacing, line spacing and direction (untitled: the Paragraph pane heads it). */
export declare const PARAGRAPH_SPACING_SECTION: ParagraphFieldsSection;
/** Character spacing (untitled: the Font pane heads it). */
export declare const CHARACTER_SPACING_SECTION: ParagraphFieldsSection;
/** The paragraph fields as a section list, what a generic renderer takes. */
export declare const PARAGRAPH_SPACING_SECTIONS: readonly ParagraphFieldsSection[];
/** The character spacing field as a section list. */
export declare const CHARACTER_SPACING_SECTIONS: readonly ParagraphFieldsSection[];
//# sourceMappingURL=paragraph-fields.d.ts.map