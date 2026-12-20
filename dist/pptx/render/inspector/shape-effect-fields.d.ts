/**
 * The shape Effects sections of the inspector (Format Shape > Effects) as
 * field descriptors every binding draws with its one generic renderer: outer
 * shadow, inner shadow, glow and soft edges here, reflection, blur and the top
 * bevel in `shape-effect-fields-more.ts`, the full list in `SHAPE_EFFECT_SECTIONS`.
 *
 * The descriptors edit a `ShapeStyle` and produce a `Partial<ShapeStyle>`:
 * merge it into the element with `shapeQuickStylePatch` (bindings that patch
 * elements) or hand it to a shape-style update path as is. Reading and
 * clamping reuse the effect state helpers (`effects-helpers.ts`), so the
 * defaults a field shows are the ones the toggle writes.
 *
 * @module render/inspector/shape-effect-fields
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { InspectorFieldDescriptor, InspectorFieldValue, InspectorSectionDescriptor } from './inspector-field-model.js';
/** What the Effects descriptors edit: the selected shape's style (absent for none). */
export type ShapeEffectTarget = ShapeStyle | undefined;
export type ShapeEffectField = InspectorFieldDescriptor<ShapeEffectTarget, Partial<ShapeStyle>>;
export type ShapeEffectSection = InspectorSectionDescriptor<ShapeEffectTarget, Partial<ShapeStyle>>;
export declare const num: (v: InspectorFieldValue) => number;
export declare const fx: (section: string, field: string) => string;
export declare const OUTER_SHADOW: ShapeEffectSection;
export declare const INNER_SHADOW: ShapeEffectSection;
export declare const GLOW: ShapeEffectSection;
export declare const SOFT_EDGE: ShapeEffectSection;
//# sourceMappingURL=shape-effect-fields.d.ts.map