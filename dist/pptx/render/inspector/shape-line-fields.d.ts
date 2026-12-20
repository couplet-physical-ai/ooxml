/**
 * The shape Line options of the inspector (Format Shape > Fill & Line > Line):
 * width, transparency, dash type, compound type, join and cap, as one untitled
 * section of field descriptors every binding draws with its one generic
 * renderer. The line colour stays with each binding's theme colour picker.
 *
 * Like the Effects descriptors these edit a `ShapeStyle` and produce a
 * `Partial<ShapeStyle>`; the option catalogues are the shared
 * `stroke-dash-options.ts` and `stroke-line-style-options.ts` lists.
 *
 * @module render/inspector/shape-line-fields
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type ShapeLineSection = InspectorSectionDescriptor<ShapeStyle | undefined, Partial<ShapeStyle>>;
/** The Line options section (no title: each pane heads it with its line colour). */
export declare const SHAPE_LINE_SECTION: ShapeLineSection;
/** The Line options as a section list, what a generic renderer takes. */
export declare const SHAPE_LINE_SECTIONS: readonly ShapeLineSection[];
//# sourceMappingURL=shape-line-fields.d.ts.map