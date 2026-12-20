import type { PdfShading } from 'ooxml-core/pdf/write';
import type { Matrix, Rgba } from './pdf-vector-display-list.js';
/** A computed colour; `null` for transparent; `undefined` when it cannot be read. */
export declare function cssColor(value: string | null | undefined): Rgba | null | undefined;
/**
 * A computed `transform` as a 2-D matrix; `undefined` for a 3-D transform that is not flat
 * (perspective, or depth that changes the picture).
 */
export declare function cssMatrix(value: string): Matrix | undefined;
/** `transform-origin` in px, relative to the border box. */
export declare function cssOrigin(value: string, width: number, height: number): [number, number];
/** Rounded rectangle path data; `radii` are [top-left, top-right, bottom-right, bottom-left]. */
export declare function roundedRectPath(x: number, y: number, w: number, h: number, radii?: readonly [number, number, number, number]): string;
/** One corner radius (`8px` or `8px 4px`); `undefined` when elliptical. */
export declare function cornerRadius(value: string): number | undefined;
/**
 * A computed `clip-path` as path data in the element's border-box px, `null` for none, and
 * `undefined` for a value this cannot represent (`url()`, a shape with a reference box other
 * than the border box).
 */
export declare function clipPathData(value: string, width: number, height: number): {
    d: string;
    evenOdd: boolean;
} | null | undefined;
/** Split a CSS list on top-level commas (not those inside parentheses). */
export declare function splitTopLevel(value: string): string[];
/**
 * One computed `linear-gradient(...)` as an axial shading over a `width` x `height` box, in
 * box px. `undefined` for anything else (radial, conic, repeating, hints, lengths in stops).
 */
export declare function linearGradientShading(value: string, width: number, height: number): {
    shading: PdfShading;
    opacity: number;
    variableOpacity: boolean;
} | undefined;
//# sourceMappingURL=pdf-vector-css.d.ts.map