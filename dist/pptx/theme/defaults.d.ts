import type { ViewerTheme, ViewerThemeColors } from './types.js';
/**
 * Default dark-theme color values.
 *
 * These correspond to the built-in dark UI of the PowerPoint viewer and
 * use Tailwind's gray palette as the neutral scale with indigo as the
 * primary accent.
 */
export declare const defaultThemeColors: ViewerThemeColors;
/** Default border-radius. */
export declare const defaultRadius = "0.5rem";
/**
 * Built-in light-theme color values, companion to {@link defaultThemeColors}
 * (which is itself a dark palette despite the name). Pass `lightTheme` to the
 * viewer's `theme` prop to opt into a light UI without picking the vermilion brand.
 */
export declare const lightThemeColors: ViewerThemeColors;
/** Light theme, ready for the viewer's `theme` prop. */
export declare const lightTheme: ViewerTheme;
//# sourceMappingURL=defaults.d.ts.map