import type { DiagramColorEntry } from 'ooxml-core/diagram';
import type { PptxElement, SmartArtLayoutType, PptxSmartArtData, SmartArtColorScheme, SmartArtStyle } from 'ooxml-core/pptx';
/** `data` with `patch` merged, drawing shapes rebuilt when a structural edit cleared them. */
export declare function applySmartArtDataPatch(data: PptxSmartArtData, patch: Partial<PptxSmartArtData>, box?: {
    width: number;
    height: number;
}, elementId?: string): PptxSmartArtData;
/**
 * The fields a layout switch changes, for a binding that sends a patch rather
 * than the whole data. A switch also CLEARS the previous layout's parsed
 * `layoutDefinition` and `presLayoutVars`; a patch that leaves them out keeps
 * them on the element, and the layout engine then runs the old definition ahead
 * of the new family (the diagram keeps its old arrangement or breaks).
 * `drawingShapes` is forwarded cleared so the shapes are rebuilt.
 */
export declare function smartArtLayoutSwitchPatch(data: PptxSmartArtData, layout: SmartArtLayoutType): Partial<PptxSmartArtData>;
/**
 * `data` switched to layout `layout`: {@link smartArtLayoutSwitchPatch} merged onto it. For a
 * binding that applies whole data rather than a patch; every binding's layout switcher uses it so
 * all of them lay the diagram out with the family's built-in layout.
 */
export declare function switchSmartArtLayoutData(data: PptxSmartArtData, layout: SmartArtLayoutType): PptxSmartArtData;
/** The element patch for a SmartArt style / colour change, or null for a non-SmartArt. */
export declare function smartArtElementPatch(element: PptxElement | null, patch: Partial<PptxSmartArtData>): {
    elementId: string;
    patch: Partial<PptxElement>;
} | null;
export interface SmartArtColorEntry {
    id: SmartArtColorScheme;
    section: 'colorful' | 'accent1' | 'accent2';
    /** PowerPoint's gallery name. */
    name: string;
    labelKey: string;
    /** Theme accents the scheme fills nodes with, in cycle order. */
    accents: DiagramColorEntry['accents'];
}
/** The product-neutral catalogue (`ooxml-core/diagram`) with the pptx dictionary keys. */
export declare const SMARTART_COLOR_ENTRIES: readonly SmartArtColorEntry[];
export interface SmartArtStyleEntry {
    id: SmartArtStyle;
    name: string;
    labelKey: string;
}
export declare const SMARTART_STYLE_ENTRIES: readonly SmartArtStyleEntry[];
/** The patch that applies built-in layout `layoutId`, or `undefined` while the library loads. */
export declare function smartArtBuiltinLayoutPatch(data: PptxSmartArtData, layoutId: string): Partial<PptxSmartArtData> | undefined;
//# sourceMappingURL=smartart-gallery-patch.d.ts.map