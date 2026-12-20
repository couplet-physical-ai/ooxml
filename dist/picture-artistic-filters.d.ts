/**
 * Build the inner `<filter>` markup for a complex artistic effect.
 * Mirrors React's `buildFilterPrimitives`. Returns `undefined` for effects that
 * don't need an SVG filter (handled via CSS instead).
 */
export declare function buildArtisticFilterMarkup(effectName: string, radius: number): string | undefined;
export declare function buildSimpleArtisticCss(effect: string, radius: number): string;
export declare const ARTISTIC_PREVIEW_EFFECTS: Set<string>;
