export { escapeSvgText, safeColor, svgTile } from '../../../ribbon/svg-preview.js';
/**
 * SVG builders for gallery tiles. Every tile is one self-contained `<svg>`
 * string, so each binding injects it verbatim (`dangerouslySetInnerHTML`,
 * `v-html`, `[innerHTML]` through a trusted value, `{@html}`, `innerHTML`)
 * and the five galleries cannot drift in how a preset LOOKS.
 *
 * Inputs are catalogue data and theme colours only; {@link escapeSvgText} and
 * {@link safeColor} still guard every interpolated value.
 *
 * @module render/ribbon-galleries/gallery-preview-svg
 */
import type { ShapeStyle } from 'ooxml-core/pptx';
/** A paint for a tile: flat colour or a linear gradient. */
export interface TilePaint {
    color?: string;
    opacity?: number;
    /** Gradient stops (position 0-100). */
    stops?: ReadonlyArray<{
        color: string;
        position: number;
        opacity?: number;
    }>;
    /** Gradient angle in degrees (OOXML `lin/@ang` / 60000). */
    angle?: number;
}
/** The decoration a shape/text tile can carry. */
export interface TileEffects {
    shadow?: {
        color: string;
        opacity: number;
        blur: number;
        dx: number;
        dy: number;
        inner?: boolean;
    };
    glow?: {
        color: string;
        opacity: number;
        radius: number;
    };
    softEdge?: number;
    reflection?: {
        startOpacity: number;
        endPosition: number;
        distance: number;
    };
}
/** `id` made safe for an SVG id / url() reference. */
export declare function svgId(raw: string): string;
/** Build the `fill` attribute value plus any `<defs>` it needs. */
export declare function paintDefs(paint: TilePaint | undefined, id: string): {
    defs: string;
    fill: string;
};
export interface ShapeTileSpec {
    id: string;
    width: number;
    height: number;
    fill?: TilePaint;
    stroke?: {
        color: string;
        width: number;
        opacity?: number;
        dash?: string;
    };
    effects?: TileEffects;
    /** Preview text drawn centred inside the shape. */
    text?: {
        value: string;
        color: string;
    };
    /** `rect` (default), `roundRect` or `ellipse`. */
    geometry?: 'rect' | 'roundRect' | 'ellipse';
    inset?: number;
}
/** A shape tile: the preview for shape, picture and effect presets. */
export declare function shapeTileSvg(spec: ShapeTileSpec): string;
/** Map a flat `ShapeStyle` (as the load path resolves it) to tile inputs. */
export declare function tileSpecFromShapeStyle(id: string, style: ShapeStyle, size: {
    width: number;
    height: number;
}, textColor?: string): ShapeTileSpec;
//# sourceMappingURL=gallery-preview-svg.d.ts.map