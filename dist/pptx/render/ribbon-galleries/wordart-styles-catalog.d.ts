/**
 * PowerPoint's WordArt styles, as PowerPoint writes them.
 *
 * Ground truth: `scripts/capture-gallery-writes-com.ps1` sets
 * `TextFrame2.WordArtformat = 0..29` (`msoTextEffect1..30`) on 30 fresh text
 * boxes and saves the deck; each entry below is that capture's `a:rPr` (and,
 * for 21-29, the `a:bodyPr` 3-D) verbatim, colours spelled with
 * `gallery-color-spec` (`'accent1 satMod:200000'` = `<a:schemeClr
 * val="accent1"><a:satMod val="200000"/>`). EMU, 60000ths of a degree and
 * 1000ths of a percent throughout. The tile names describe fill / outline /
 * effect (PowerPoint's own tooltips for these legacy styles are not exposed
 * through COM).
 *
 * @module render/ribbon-galleries/wordart-styles-catalog
 */
import type { WordArtStyleSpec } from './wordart-style-spec.js';
/** Styles 0-20 (flat); 21-29 are in `wordart-styles-catalog-3d.ts`. */
export declare const WORDART_FLAT_STYLES: readonly WordArtStyleSpec[];
//# sourceMappingURL=wordart-styles-catalog.d.ts.map