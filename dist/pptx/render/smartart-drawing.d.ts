/**
 * smartart-drawing.ts: Drawing-shape view-model helpers for the SmartArt
 * renderer, shared across the React, Vue, and Angular bindings.
 *
 * These back the **pre-computed drawing-shapes** path
 * (`smartArtData.drawingShapes`), which the core engine extracts from
 * `ppt/diagrams/drawing*.xml`. That path is preferred when present and is
 * independent of the SVG-fallback layout engine (`computeSmartArtLayout` in
 * `smartart-layout`), which only runs when no drawing shapes exist.
 *
 * Pure TypeScript (no framework imports). Style helpers (`styleStroke`,
 * `styleShadow`) are reused from `smartart-layout-helpers`.
 */
import type { PptxSmartArtChrome, PptxSmartArtData, PptxSmartArtDrawingShape, SmartArtColorScheme, SmartArtStyle } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
import type { RenderedGradient } from './smartart-drawing-gradient.js';
import { drawingShapeFillOpacity, drawingShapeLabelColor } from './smartart-drawing-label-color.js';
import type { DrawingViewBox } from './smartart-drawing-viewbox.js';
import type { SvgTextLine } from './svg-text-lines.js';
export { refreshSmartArtPictureImage } from './smartart-picture-image.js';
/** Built-in named colour palettes (mirrors the Vue/React `PALETTES`). */
export declare const PALETTES: Record<SmartArtColorScheme, string[]>;
export { drawingShapeFillOpacity, drawingShapeLabelColor };
export { computeDrawingViewBox } from './smartart-drawing-viewbox.js';
export type { DrawingViewBox } from './smartart-drawing-viewbox.js';
export type { RenderedGradient, RenderedGradientStop } from './smartart-drawing-gradient.js';
export declare const DEFAULT_PALETTE: string[];
/** Pick a colour from `palette`, wrapping `index` around its length. */
export declare function paletteColour(index: number, palette: string[]): string;
/**
 * Resolve the active colour palette for a SmartArt diagram.
 *
 * Priority: colorTransform fill colours → named scheme → default (colorful1).
 */
export declare function resolvePalette(data: PptxSmartArtData | undefined): string[];
/**
 * CSS style map for the chrome wrapper `<div>`. Applies background colour
 * and/or outline border when `chrome` is present.
 */
export declare function buildChromeStyle(chrome: PptxSmartArtChrome | undefined): CssStyleMap;
/**
 * Which SVG primitive paints a cached shape's body. One discriminant rather than
 * a set of booleans, so a binding's template is a single switch and adding a
 * primitive cannot leave four bindings behind.
 */
export type RenderedShapeKind = 'image' | 'ellipse' | 'path' | 'rect';
/** Projected view-model for a single pre-computed drawing shape. */
export interface RenderedShape {
    key: string;
    /** Which primitive paints the body; see {@link RenderedShapeKind}. */
    kind: RenderedShapeKind;
    /** Preset path and placement transform, set when `kind === 'path'`. */
    pathData?: string;
    pathTransform?: string;
    /**
     * Gradient to emit in `<defs>` and reference from {@link fill}, when the
     * cached shape carries `a:gradFill`.
     */
    gradient?: RenderedGradient;
    x: number;
    y: number;
    width: number;
    height: number;
    rx: number;
    cx: number;
    cy: number;
    /** Paint for the body, or `'none'` when the shape declares `a:noFill`. */
    fill: string;
    /**
     * Opacity (0..1) to paint a solid {@link fill} at, from the cached colour's
     * `a:alpha`; absent when opaque. Maps onto SVG `fill-opacity`.
     */
    fillOpacity?: number;
    stroke: string;
    strokeWidth: number;
    transform: string | undefined;
    /**
     * Picture fill to draw in place of the body, when the cached shape carries a
     * resolved `a:blipFill`. SmartArt icon layouts are built from these, and a
     * renderer that only paints `fill` turns each icon into a coloured box.
     */
    imageUrl: string | undefined;
    /** Original media needed only while a nonlinear pixel preview is resolving. */
    pictureSource?: PptxSmartArtDrawingShape;
    /**
     * The shape's authored text, wrapped to its own width and vertically centred
     * on {@link textY}. Cached SmartArt text is real sentence content, so it is
     * wrapped rather than cut: dropping the tail of a sentence loses information
     * the deck was written to carry. Each entry is ready to place as one
     * `<tspan>` at `textX` / its own `y`.
     */
    textLines: SvgTextLine[];
    textX: number;
    textY: number;
    textWidth: number;
    textHeight: number;
    fontColor: string;
    fontSize: number;
    fontFamily?: string;
    fontWeight?: number;
    fontStyle?: 'normal' | 'italic';
}
/**
 * Project raw `PptxSmartArtDrawingShape`s into `RenderedShape` view-models,
 * rebasing positions relative to the viewBox origin.
 */
export declare function projectDrawingShapes(elementId: string, shapes: PptxSmartArtDrawingShape[], viewBox: DrawingViewBox, palette: string[], style: SmartArtStyle): RenderedShape[];
/** Drop-shadow filter string for the given style intensity. */
export declare function styleShadowFilter(style: SmartArtStyle): string | undefined;
//# sourceMappingURL=smartart-drawing.d.ts.map