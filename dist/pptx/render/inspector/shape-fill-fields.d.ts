/**
 * The shape Fill options of the inspector (Format Shape > Fill & Line > Fill):
 * the fill kind (no fill, solid, gradient, picture, pattern, slide background)
 * and the plain fields each kind shows (transparency; the gradient presets,
 * type, direction and angle of `shape-fill-gradient-fields.ts`; the picture
 * tiling and stretch offsets of `shape-fill-picture-fields.ts`), as field
 * descriptors every binding draws with its one generic renderer.
 *
 * Like the Line descriptors these read a `ShapeStyle` and write a
 * `Partial<ShapeStyle>`. The compound controls (the colour pickers with their
 * theme grids, the gradient stop list, the pattern swatches and the picture
 * source) are not fields: `shape-fill-actions.ts` resolves what they show and
 * turns their events into the same style patches.
 *
 * @module render/inspector/shape-fill-fields
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { InspectorFieldOption, InspectorSectionDescriptor } from './inspector-field-model.js';
/** The fill kinds of PowerPoint's Fill pane, in its order. */
export type ShapeFillMode = 'none' | 'solid' | 'gradient' | 'image' | 'pattern' | 'background';
/** What the Fill descriptors read and write. */
export type ShapeFillTarget = ShapeStyle | undefined;
export type ShapeFillSection = InspectorSectionDescriptor<ShapeFillTarget, Partial<ShapeStyle>>;
/** The preset a shape switching into a pattern fill starts with. */
export declare const DEFAULT_PATTERN_PRESET = "pct20";
/** The second colour of a new pattern fill. */
export declare const DEFAULT_PATTERN_BACKGROUND = "#ffffff";
/** The fill kinds a binding's fill select offers. */
export declare const SHAPE_FILL_MODE_OPTIONS: readonly InspectorFieldOption[];
/** Whether `color` is a colour a picker can show (not `transparent` or missing). */
export declare function isUsableFillColor(color: string | undefined): color is string;
/** The fill colour a picker shows: the shape's own, else the default fill. */
export declare function shapeFillColorOf(style: ShapeFillTarget): string;
/** The fill kind `style` paints with, as the fill select shows it. */
export declare function shapeFillModeOf(style: ShapeFillTarget): ShapeFillMode;
/**
 * The style change that switches `style` to fill kind `mode`. Each kind gets
 * the defaults it needs to paint: a gradient gets two stops (the current fill
 * colour to white) when it has none, a pattern its preset and second colour, a
 * picture its stretch mode. Leaving a slide background fill clears the flag.
 */
export declare function shapeFillModeChange(style: ShapeFillTarget, mode: ShapeFillMode): Partial<ShapeStyle>;
/** The fill select (untitled: each pane heads it). */
export declare const SHAPE_FILL_MODE_SECTION: ShapeFillSection;
/**
 * The plain fields of the chosen fill kind, drawn after a binding's solid
 * colour picker and before the gradient stops: transparency; for a gradient
 * the Preset gradients gallery (with a deck theme), Type, Direction and
 * Angle; for a picture its tiling or stretch offsets. `themeColorMap` is the
 * deck's resolved theme colours, which the presets are built from.
 */
export declare function shapeFillOptionsSection(themeColorMap?: Readonly<Record<string, string>>): ShapeFillSection;
/** {@link shapeFillOptionsSection} as a section list, what a generic renderer takes. */
export declare function shapeFillOptionsSections(themeColorMap?: Readonly<Record<string, string>>): readonly ShapeFillSection[];
/** The fill kind's plain fields without a deck theme (no Preset gradients gallery). */
export declare const SHAPE_FILL_OPTIONS_SECTION: ShapeFillSection;
/** The fill select as a section list, what a generic renderer takes. */
export declare const SHAPE_FILL_MODE_SECTIONS: readonly ShapeFillSection[];
/** The fill kind's plain fields as a section list. */
export declare const SHAPE_FILL_OPTIONS_SECTIONS: readonly ShapeFillSection[];
//# sourceMappingURL=shape-fill-fields.d.ts.map