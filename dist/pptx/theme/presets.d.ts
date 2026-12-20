import type { ViewerTheme, ViewerThemeColors } from './types.js';
/**
 * Built-in "vermilion" theme presets.
 *
 * These mirror the pptx-viewer brand used on the documentation site:
 * a warm paper canvas in light mode, a dimmed presenter room in dark
 * mode, and the vermilion accent in both. Pass one to the viewer's
 * `theme` prop (React/Vue) or `provideViewerTheme` (Angular), or spread
 * the color objects to derive your own variant.
 */
/** Light "paper" palette: a projection screen in a bright room. */
export declare const vermilionLightColors: ViewerThemeColors;
/** Dark "presenter" palette: the presenter room with the lights down. */
export declare const vermilionDarkColors: ViewerThemeColors;
/** Shared border-radius for the vermilion presets (slightly sharper than the default). */
export declare const vermilionRadius = "0.375rem";
/** Light vermilion theme, ready for the viewer's `theme` prop. */
export declare const vermilionLightTheme: ViewerTheme;
/** Dark vermilion theme, ready for the viewer's `theme` prop. */
export declare const vermilionDarkTheme: ViewerTheme;
//# sourceMappingURL=presets.d.ts.map