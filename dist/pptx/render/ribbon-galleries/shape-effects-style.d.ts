/**
 * Shape Effects picks as `ShapeStyle` edits. Each pick REPLACES exactly one
 * effect family (shadow, reflection, glow, soft edge, bevel, 3-D rotation)
 * and leaves every other family, the fill and the outline as they were,
 * which is what PowerPoint's Shape Effects menu does.
 *
 * Colours are written the way PowerPoint writes them: the black shadow
 * presets as `<a:prstClr val="black">` and the glow as `<a:schemeClr
 * val="accentN">`, by handing the effect writer the colour node as the
 * "original" XML with a matching resolved hex (`mergeEffectNode` re-emits a
 * colour choice verbatim while the resolved colour and opacity still agree).
 *
 * @module render/ribbon-galleries/shape-effects-style
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
import type { ReflectionPresetSpec, ShadowPresetSpec } from 'ooxml-core/drawingml';
export declare const EMU_PER_PX = 9525;
export declare const EMU_PER_PT = 12700;
export type ShapeEffectFamily = 'shadow' | 'reflection' | 'glow' | 'softEdge' | 'bevel' | 'rotation';
/** Pixel offsets of a shadow `dist`/`dir` pair (for renderers that read offsets). */
export declare function shadowOffsets(distEmu: number, dir: number): {
    x: number;
    y: number;
};
/** Apply a shadow preset (or `null` for No Shadow). */
export declare function withShadowPreset(style: ShapeStyle, spec: ShadowPresetSpec | null): ShapeStyle;
/** Apply a reflection preset (or `null` for No Reflection). */
export declare function withReflectionPreset(style: ShapeStyle, spec: ReflectionPresetSpec | null): ShapeStyle;
/** Apply a glow (`sizePt` x theme accent), or `null` for No Glow. */
export declare function withGlow(style: ShapeStyle, glow: {
    sizePt: number;
    scheme: string;
    hex: string;
} | null): ShapeStyle;
/** Apply a soft edge of `sizePt`, or `null` for No Soft Edges. */
export declare function withSoftEdge(style: ShapeStyle, sizePt: number | null): ShapeStyle;
/** Apply a top bevel preset, or `null` for No Bevel (other 3-D settings survive). */
export declare function withBevel(style: ShapeStyle, preset: string | null): ShapeStyle;
/** Apply a camera preset, or `null` for No Rotation. */
export declare function withRotation(style: ShapeStyle, preset: string | null): ShapeStyle;
//# sourceMappingURL=shape-effects-style.d.ts.map