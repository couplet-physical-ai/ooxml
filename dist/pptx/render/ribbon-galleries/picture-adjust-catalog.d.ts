/**
 * Preset tables for the Picture Format > Adjust galleries (Corrections, Color).
 * Pure data: each preset carries the value it writes onto the picture's
 * `imageEffects` (the a14 Corrections / Color fields core already parses,
 * renders and serialises), in the units the model stores.
 *
 * @module render/ribbon-galleries/picture-adjust-catalog
 */
/** Sharpen/Soften presets in percent: negative softens, positive sharpens. */
export declare const SHARPEN_SOFTEN_PERCENTS: readonly [-50, -25, 0, 25, 50];
/** Brightness / contrast steps in percent, as PowerPoint's 5x5 grid. */
export declare const BRIGHTNESS_CONTRAST_STEPS: readonly [-40, -20, 0, 20, 40];
/** Colour saturation presets in percent (100 is unchanged). */
export declare const SATURATION_PERCENTS: readonly [0, 33, 66, 100, 133, 166, 200, 300, 400];
/** Colour temperature presets in Kelvin (6500 is neutral). */
export declare const TEMPERATURES_K: readonly [4700, 5300, 5900, 6500, 7200, 8000, 8800, 9600, 10600];
/** `a14:saturation/@sat` percent that leaves the picture unchanged. */
export declare const NEUTRAL_SATURATION_PERCENT = 100;
/** `a14:colorTemperature/@colorTemp` Kelvin value that leaves the picture unchanged. */
export declare const NEUTRAL_TEMPERATURE_K = 6500;
/** Black and White thresholds in percent (`a:biLevel/@thresh`). */
export declare const BI_LEVEL_THRESHOLDS: readonly [25, 50, 75];
/** `a:lum` values of PowerPoint's Washout recolor. */
export declare const WASHOUT_LUM: {
    readonly bright: 70;
    readonly contrast: -70;
};
/** Sepia as PowerPoint writes it: a black to warm-tan duotone. */
export declare const SEPIA_DUOTONE: {
    readonly color1: '#000000';
    readonly color2: '#D9C3A5';
};
/** Theme accent slots offered as duotone recolors, with fallbacks (Office theme). */
export declare const RECOLOR_ACCENTS: ReadonlyArray<{
    key: string;
    fallback: string;
}>;
/** Signed percent for a label: `+20`, `-40`, `0`. */
export declare function signedPercent(value: number): string;
/** `color` mixed toward `target` by `amount` (0..1), as an upper-case `#RRGGBB`. */
export declare function mixHex(color: string, target: string, amount: number): string;
/** The duotone colour pair of an accent recolor: black-to-accent (Dark), shade-to-white (Light). */
export declare function accentDuotone(accentHex: string, variant: 'dark' | 'light'): {
    color1: string;
    color2: string;
};
/** Resolve accent `slot` from the deck's theme colour map, else the Office fallback. */
export declare function resolveAccentHex(themeColorMap: Readonly<Record<string, string>> | undefined, slot: {
    key: string;
    fallback: string;
}): string;
//# sourceMappingURL=picture-adjust-catalog.d.ts.map