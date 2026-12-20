/**
 * Gallery tiles for Office's built-in SmartArt colour and quick-style definitions (the full
 * Change Colors and SmartArt Styles catalogue of `ooxml-core/diagram`): three boxes coloured the
 * way a definition's `node1` label fills and outlines them, with its effect strength, bevel and
 * spatial camera suggested. A tile is a hint for picking, not a rendering of the definition.
 */
import type { DiagramNativeColorEntry, DiagramNativeStyleEntry } from 'ooxml-core/diagram';
import type { SmartArtTileSize } from './tiles.js';
/** Resolved theme colours by scheme name (`accent1`, `lt1`, `dk2`, ...), as CSS colours. */
export type SmartArtThemeColors = Partial<Record<string, string>>;
/**
 * The fills a colour definition's `node1` label gives `count` nodes: `span` blends the list across
 * the nodes, `cycle` repeats it, `repeat` keeps the last colour. An approximation of DiagramML's
 * colour application (no hue direction), for tiles and for an editor that recolours shapes.
 */
export declare function smartArtDefinitionFills(entry: DiagramNativeColorEntry, theme: SmartArtThemeColors, count?: number): string[];
/** A Change Colors tile for a built-in colour definition. */
export declare function smartArtColorDefinitionTileSvg(entry: DiagramNativeColorEntry, theme: SmartArtThemeColors, size: SmartArtTileSize): string;
/** A SmartArt Styles tile for a built-in quick-style definition, drawn in `accent`. */
export declare function smartArtStyleDefinitionTileSvg(entry: DiagramNativeStyleEntry, accent: string | undefined, size: SmartArtTileSize): string;
