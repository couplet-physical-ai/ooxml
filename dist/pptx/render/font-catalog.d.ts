import type { FontCatalogInput as SharedFontCatalogInput, FontCatalogEntry as SharedFontCatalogEntry, FontCatalogGroup as SharedFontCatalogGroup } from '../../fonts/catalog.js';
export type { FontCatalogGroupId } from '../../fonts/catalog.js';
/** One supported upright Google Fonts weight, stored as a PowerPoint typeface. */
export interface FontCatalogVariant {
    /** The family name to write into the run's fontFamily, not a CSS stack. */
    family: string;
    /** The CSS weight selected by this name. */
    weight: number;
}
export interface FontCatalogEntry extends SharedFontCatalogEntry {
    /** Supported upright weights, including the plain family for 400, when requested. */
    variants?: readonly FontCatalogVariant[];
}
export interface FontCatalogGroup extends Omit<SharedFontCatalogGroup, 'entries'> {
    entries: FontCatalogEntry[];
}
export interface FontCatalogInput extends SharedFontCatalogInput {
    /** Include supported Google Fonts weights. Defaults to false for compatibility. */
    includeWeightVariants?: boolean;
}
/**
 * Group the PPTX picker fonts. Opt in to variants to receive only weights the
 * bundled Google Fonts metadata supports. Local embedded/custom families and
 * unknown names keep their own faces; their availability cannot be inferred.
 * This runtime entry is DOM-free: ooxml-ui/pptx/render/font-catalog.
 */
export declare function buildFontCatalog(input?: FontCatalogInput): FontCatalogGroup[];
export declare function resolveDefaultFontFamily(placeholderType: string | undefined, themeFonts: {
    heading?: string;
    body?: string;
} | undefined, fallback?: string): string;
//# sourceMappingURL=font-catalog.d.ts.map