/**
 * SmartArt gallery tiles every product draws: a small diagram per layout family (list, process,
 * cycle, hierarchy, ...) in Accent 1, and a three-box process filled in a colour scheme's accents
 * or in Accent 1 with a style's effect, both on a white card. SVG markup only, from trusted
 * geometry and sanitised colours. Moved from the PowerPoint UI
 * (`pptx/render/ribbon-galleries/smartart-layout-tiles.ts` and `smartart-gallery-tiles.ts`).
 */
import type { DiagramStyleIntensity } from 'ooxml-core/diagram';
export interface SmartArtTileSize {
    width: number;
    height: number;
}
/** A layout family's tile; unknown families fall back to a row of three boxes. */
export declare function smartArtLayoutTileSvg(type: string, fill: string | undefined, size: SmartArtTileSize): string;
/** Three boxes with arrow gaps, filled with `fills` (cycled) and an optional effect. */
export declare function smartArtTileSvg(id: string, fills: readonly string[], style: DiagramStyleIntensity, size: SmartArtTileSize): string;
