/**
 * smart-art-presets.ts: the SmartArt insert-gallery catalogue as PowerPoint names it. The
 * catalogue itself is product-neutral (`DIAGRAM_INSERT_PRESETS` / `DIAGRAM_INSERT_CATEGORIES` in
 * `ooxml-core/diagram`); this module adds the pptx translation keys and keeps the historical
 * `PRESETS` / `CATEGORIES` import surface every binding and test uses.
 */
import type { DiagramInsertCategory } from 'ooxml-core/diagram';
import type { SmartArtLayout } from 'ooxml-core/pptx';
/** The five categories surfaced in the dialog's left sidebar. */
export type SmartArtCategory = DiagramInsertCategory;
/** A single entry in the SmartArt insert gallery. */
export interface SmartArtPreset {
    /** Core layout kind this preset inserts. */
    layout: SmartArtLayout;
    /** Display label (English fallback). */
    label: string;
    /** Translation key resolving to the label. */
    labelKey: string;
    /** Sidebar category. */
    category: SmartArtCategory;
    /** Default node texts to seed the new SmartArt with. */
    defaultItems: string[];
}
/** Dictionary key of a preset's name. */
export declare const smartArtPresetLabelKey: (layout: string) => string;
/** Dictionary key of an insert category's name. */
export declare const smartArtCategoryLabelKey: (category: string) => string;
/** Dictionary key of an insert category's description. */
export declare const smartArtCategoryDescriptionKey: (category: string) => string;
export declare const PRESETS: SmartArtPreset[];
/** Sidebar tabs, in display order. */
export declare const CATEGORIES: Array<{
    id: SmartArtCategory;
    label: string;
    labelKey: string;
}>;
//# sourceMappingURL=smart-art-presets.d.ts.map