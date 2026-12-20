import type { ShapeStyle } from 'ooxml-core/pptx';
import type { InspectorFieldDescriptor, InspectorFieldOption } from './inspector-field-model.js';
import type { ShapeFillTarget } from './shape-fill-fields.js';
type GradientField = InspectorFieldDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;
type ThemeColorMap = Readonly<Record<string, string>>;
/** The gradient kinds of the Type select. */
export type ShapeGradientKind = 'linear' | 'radial' | 'rectangular' | 'path';
export declare const SHAPE_GRADIENT_KIND_OPTIONS: readonly InspectorFieldOption[];
/** The gradient kind `style` paints. */
export declare function shapeGradientKindOf(style: ShapeFillTarget): ShapeGradientKind;
/** The style change that makes the gradient of `style` a `kind` gradient. */
export declare function shapeGradientKindChange(style: ShapeFillTarget, kind: ShapeGradientKind): Partial<ShapeStyle>;
/** The Direction gallery's choices for the gradient of `style`. */
export declare function shapeGradientDirectionOptions(style: ShapeFillTarget): InspectorFieldOption[];
/** The Direction gallery's current choice ('' when the gradient matches none). */
export declare function shapeGradientDirectionOf(style: ShapeFillTarget): string;
/** The style change a Direction gallery choice makes. */
export declare function shapeGradientDirectionChange(value: string): Partial<ShapeStyle>;
/**
 * The style change that applies preset `id`, its stops resolved against the
 * deck's theme colours; `{}` for an unknown id or a theme without the accent.
 */
export declare function shapeGradientPresetChange(id: string, themeColorMap: ThemeColorMap | undefined): Partial<ShapeStyle>;
/** The Preset gradients gallery's choices for a deck theme (none without one). */
export declare function shapeGradientPresetOptions(themeColorMap: ThemeColorMap | undefined): InspectorFieldOption[];
/** The Preset gradients gallery for a deck theme; `undefined` without a theme. */
export declare function shapeGradientPresetField(themeColorMap: ThemeColorMap | undefined): GradientField | undefined;
/** The gradient Type select. */
export declare const SHAPE_GRADIENT_KIND_FIELD: GradientField;
/** The Direction gallery (linear, radial and rectangular gradients). */
export declare const SHAPE_GRADIENT_DIRECTION_FIELD: GradientField;
export {};
//# sourceMappingURL=shape-fill-gradient-fields.d.ts.map