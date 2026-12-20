export type TableStyleSectionId = 'bestMatch' | 'light' | 'medium' | 'dark';
export interface TableStyleGalleryEntry {
    /** The `a:tableStyleId` GUID PowerPoint writes. */
    id: string;
    /** PowerPoint's English name (`Table.Style.Name`). */
    name: string;
    /** i18n key under `pptx.gallery.tableStyles.` plus its interpolation values. */
    labelKey: string;
    labelParams?: Record<string, string | number>;
}
export interface TableStyleGallerySection {
    id: TableStyleSectionId;
    title: string;
    entries: TableStyleGalleryEntry[];
}
/** The label key + params that spell `name` in every locale. */
export declare function tableStyleLabel(name: string): Pick<TableStyleGalleryEntry, 'labelKey' | 'labelParams'>;
/** The gallery's four sections, 74 styles in PowerPoint's order. */
export declare function tableStyleGallerySections(): TableStyleGallerySection[];
/** Normalise a GUID to the braced upper-case form the catalogue keys use. */
export declare function normaliseTableStyleId(id: string | undefined): string | undefined;
//# sourceMappingURL=table-style-gallery-catalog.d.ts.map