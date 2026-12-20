import type { PptxSmartArtDrawingShape, PptxSmartArtNode } from 'ooxml-core/pptx';
import type { DiagramNodeStylePatch } from 'ooxml-core/diagram';
import type { RibbonGalleryContext, RibbonGalleryDescriptor } from './gallery-types.js';
type StyleGallery = 'shapeStyles' | 'wordArtStyles';
export declare function smartArtStyleContext(node: PptxSmartArtNode | undefined, drawing: PptxSmartArtDrawingShape | undefined, themeColorMap: RibbonGalleryContext['themeColorMap']): RibbonGalleryContext;
export declare function smartArtShapeGallery(shapeType: string | undefined): RibbonGalleryDescriptor;
export declare function smartArtStylePick(id: StyleGallery, itemId: string, context: RibbonGalleryContext): {
    style: DiagramNodeStylePatch;
    drawing: Partial<PptxSmartArtDrawingShape>;
} | undefined;
export {};
//# sourceMappingURL=smartart-format-gallery.d.ts.map