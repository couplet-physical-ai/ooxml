/** Drop every cached canvas measurement keyed by font. Cheap; the next render measures again. */
export declare function resetFontMeasurementCaches(): void;
/**
 * Reset the caches whenever host fonts change in `set` (default: the page's `document.fonts`).
 * Idempotent per set; costs one listener.
 */
export declare function watchFontMeasurementCaches(set?: FontFaceSet | null): void;
//# sourceMappingURL=font-measure-reset.d.ts.map