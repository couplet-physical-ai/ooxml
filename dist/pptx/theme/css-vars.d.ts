import type { ViewerTheme } from './types.js';
/**
 * Convert a `ViewerTheme` into a flat `Record<string, string>` of CSS
 * custom properties (including the `--` prefix) ready to be spread onto
 * a `style` attribute.
 *
 * Only properties that differ from the built-in defaults are emitted when
 * `omitDefaults` is true (the default).
 */
export declare function themeToCssVars(theme: ViewerTheme | undefined, omitDefaults?: boolean): Record<string, string>;
/**
 * Build the complete set of CSS custom properties with all defaults.
 * Useful for generating a full fallback stylesheet.
 */
export declare function defaultCssVars(): Record<string, string>;
//# sourceMappingURL=css-vars.d.ts.map