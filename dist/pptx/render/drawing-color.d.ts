/**
 * OOXML drawing-colour resolution for the bindings: colour-choice parsing (srgb/scrgb/sys/scheme/
 * hsl/preset), the 26 colour transforms, scheme overrides and alpha. Every reader here delegates
 * to the core object-tree adapter of the shared DrawingML resolver, so the bindings resolve a
 * colour exactly as the runtime does (docs/shared/agnostic-core-plan.md, step 3).
 */
import { XmlObject } from 'ooxml-core/pptx';
export declare const DEFAULT_SCHEME_COLOR_MAP: Record<string, string>;
/**
 * Apply all 26 OOXML drawing colour transforms to a base colour.
 * Delegates to the comprehensive implementation in the editor core.
 */
export declare function applyDrawingColorTransforms(baseColor: string, colorNode: XmlObject): string;
/**
 * Resolve a colour-choice holder to `#RRGGBB`. `schemeColorOverrides` (lower-cased scheme keys)
 * replace the default scheme slots.
 */
export declare function parseDrawingColorChoice(colorNode: XmlObject | undefined, schemeColorOverrides?: Record<string, string | undefined>): string | undefined;
/** {@link parseDrawingColorChoice} on the node itself, then on its `a:solidFill`. */
export declare function parseDrawingColor(colorNode: XmlObject | undefined, schemeColorOverrides?: Record<string, string | undefined>): string | undefined;
/** The opacity the holder's colour declares (the shared resolver's alpha), or `undefined`. */
export declare function parseDrawingColorOpacity(colorNode: XmlObject | undefined): number | undefined;
//# sourceMappingURL=drawing-color.d.ts.map