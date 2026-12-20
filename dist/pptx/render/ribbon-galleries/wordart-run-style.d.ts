/**
 * A WordArt style as `TextStyle` fields: the run formatting (fill, outline,
 * effects, bold, spacing, caps) and the body 3-D (bevel, material, scene),
 * resolved against the deck theme exactly as the load path resolves the
 * captured XML, with the colour nodes kept so the writer re-emits
 * `a:schemeClr` + transforms where `TextStyle` can carry them (run fill,
 * inner shadow, glow).
 *
 * Known writer limits (the style still renders and saves, but these parts
 * are written as flat sRGB or dropped): the outline colour and outer shadow
 * colour are written as `a:srgbClr`, a gradient outline as its first stop's
 * colour, the double (`cmpd="dbl"`) outline as single, and the bevel contour
 * colour/width are not modelled by `Text3DStyle`.
 *
 * @module render/ribbon-galleries/wordart-run-style
 */
import type { TextStyle } from 'ooxml-core/pptx';
import type { WordArtStyleSpec } from './wordart-style-spec.js';
type ColorMap = Readonly<Record<string, string>> | undefined;
/** Every run field a WordArt pick owns: cleared first, then set from the style. */
export declare const WORDART_RUN_KEYS: ReadonlyArray<keyof TextStyle>;
/** The run fields style `spec` writes (every owned key present, cleared ones as undefined). */
export declare function wordArtRunStyle(spec: WordArtStyleSpec, colors: ColorMap): Partial<TextStyle>;
/** The body 3-D fields (`text3d` + `textBodyScene3d`), cleared for a flat style. */
export declare function wordArtBodyStyle(spec: WordArtStyleSpec): Pick<TextStyle, 'text3d' | 'textBodyScene3d'>;
export {};
//# sourceMappingURL=wordart-run-style.d.ts.map