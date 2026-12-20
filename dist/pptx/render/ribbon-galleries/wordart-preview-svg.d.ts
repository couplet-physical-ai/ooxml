/**
 * "Abc" tiles for the WordArt Styles gallery, drawn from the same resolved
 * `TextStyle` fields a pick writes, so a tile looks like the text it makes.
 *
 * @module render/ribbon-galleries/wordart-preview-svg
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** A WordArt tile: "Abc" in the style's fill, outline and shadow/glow/reflection. */
export declare function wordArtTileSvg(rawId: string, style: Partial<TextStyle>, size: {
    width: number;
    height: number;
}): string;
//# sourceMappingURL=wordart-preview-svg.d.ts.map