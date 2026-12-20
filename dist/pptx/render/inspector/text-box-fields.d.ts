/**
 * The Text Box options of the inspector (Format Shape > Text Options > Text
 * Box): vertical alignment, text direction, autofit, wrap and columns, as one
 * untitled section of field descriptors every binding draws with its one
 * generic renderer.
 *
 * Every field is an `a:bodyPr` property (`BODY_TEXT_STYLE_KEYS` in the core),
 * so the descriptors read the element's `TextStyle` and produce a body-level
 * `Partial<TextStyle>`: merge it with `textStylePatch` (bindings that patch
 * elements) or hand it to a text-style update path as is. The value lists are
 * the shared `text-advanced.ts` catalogues.
 *
 * @module render/inspector/text-box-fields
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
/** What the Text Box descriptors edit: the element's text style (absent for none). */
export type TextBoxTarget = TextStyle | undefined;
export type TextBoxSection = InspectorSectionDescriptor<TextBoxTarget, Partial<TextStyle>>;
/** The Text Box options section (no title: each pane heads its text options). */
export declare const TEXT_BOX_SECTION: TextBoxSection;
/** The Text Box options as a section list, what a generic renderer takes. */
export declare const TEXT_BOX_SECTIONS: readonly TextBoxSection[];
//# sourceMappingURL=text-box-fields.d.ts.map