/**
 * Text-warp (WordArt "Transform") inspector-gallery data: the full ordered list
 * of OOXML warp presets with display labels, plus a miniature SVG preview-path
 * generator used to draw each swatch. Framework-free pure data / geometry,
 * consumed by every binding's text-warp gallery (React / Vue / Angular).
 *
 * This is the UI catalogue only; the runtime warp path/CSS-transform builders
 * live in `text-warp.ts`.
 */
import type { PptxTextWarpPreset } from 'ooxml-core/pptx';
/** All standard OOXML text warp presets with display labels. */
export declare const TEXT_WARP_PRESETS: ReadonlyArray<{
    value: PptxTextWarpPreset;
    label: string;
    /** Translation key for `label`; bindings paint the translated name. */
    labelKey: string;
}>;
/** Miniature SVG preview path for a warp preset (simplified visual hint). */
export declare function warpPreviewPath(preset: PptxTextWarpPreset): string;
//# sourceMappingURL=text-warp-presets.d.ts.map