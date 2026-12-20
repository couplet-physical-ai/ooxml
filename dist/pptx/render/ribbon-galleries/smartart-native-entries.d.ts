/**
 * The full built-in SmartArt colour and quick-style catalogue (`ooxml-core/diagram`) as the
 * PowerPoint galleries show it: dictionary keys per entry and section, the applied entry of a
 * diagram, and the patch a pick makes. A pick recolours the shapes in the editor through the
 * existing colour patch and nearest style intensity (an approximation), gives them the picked
 * quick style's 3D at once (`smartart-style-3d-preview.ts`), and records the built-in definition,
 * which save writes as the part so the reopened deck carries Office's own definition.
 *
 * @module render/ribbon-galleries/smartart-native-entries
 */
import { type DiagramNativeColorEntry, type DiagramNativeStyleEntry } from 'ooxml-core/diagram';
import type { PptxSmartArtData, SmartArtColorScheme, SmartArtStyle } from 'ooxml-core/pptx';
export interface SmartArtGalleryLabel {
    labelKey: string;
    labelParams?: Record<string, number>;
}
/** The dictionary key (and parameters) of a colour entry's name. */
export declare function smartArtColorLabel(entry: DiagramNativeColorEntry): SmartArtGalleryLabel;
/** The dictionary key of a quick-style entry's name. */
export declare const smartArtStyleLabelKey: (entry: DiagramNativeStyleEntry) => string;
/** The dictionary key of a gallery section heading. */
export declare const smartArtColorSectionKey: (id: string) => string;
export declare const smartArtStyleSectionKey: (id: string) => string;
/** The built-in colour entry a diagram carries: a pick, its loaded part, or its model scheme. */
export declare function appliedSmartArtColor(data: PptxSmartArtData): string | undefined;
/** The built-in quick-style entry a diagram carries. */
export declare function appliedSmartArtStyle(data: PptxSmartArtData): string | undefined;
/** The built-in entry of a gallery item id, also accepting a model scheme or intensity. */
export declare const nativeColorOf: (itemId: string) => DiagramNativeColorEntry | undefined;
export declare const nativeStyleOf: (itemId: string) => DiagramNativeStyleEntry | undefined;
/** The model scheme a built-in colour entry is, when it is one of the five. */
export declare function modelColorScheme(entry: DiagramNativeColorEntry): SmartArtColorScheme | undefined;
/** The model intensity nearest a built-in quick style's effect strength. */
export declare function modelStyleIntensity(entry: DiagramNativeStyleEntry): SmartArtStyle;
/** The definition XML of a built-in entry, once the SmartArt library has loaded. */
export declare function builtinDefinitionXml(kind: 'colors' | 'style', uniqueId: string): string | undefined;
//# sourceMappingURL=smartart-native-entries.d.ts.map