import type { PptxSmartArtData } from 'ooxml-core/pptx';
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** The inspector edits model schemes and also displays the active ribbon-only definition. */
export declare function smartArtInspectorColors(data: PptxSmartArtData | undefined, t: Translate): {
    value: string;
    options: {
        value: string;
        label: string;
    }[];
};
/** A model scheme selected in the inspector replaces the previous definition and its fills. */
export declare function setSmartArtInspectorColor(data: PptxSmartArtData, value: string): PptxSmartArtData;
export {};
//# sourceMappingURL=smartart-inspector-colors.d.ts.map