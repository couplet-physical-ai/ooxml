/**
 * Format Painter  -  copies shape/text style properties from one element and
 * applies them to another. Pure, framework-agnostic logic shared by every
 * binding (React / Vue / Angular).
 */
import type { PptxElement, ShapeStyle, TextStyle } from 'ooxml-core/pptx';
export interface CopiedFormat {
    shapeStyle?: Partial<ShapeStyle>;
    textStyle?: Partial<TextStyle>;
}
/** Copy the paintable shape + text style off an element. */
export declare function copyFormatFromElement(element: PptxElement): CopiedFormat;
/** Merge a copied format onto a target element (only defined fields win). */
export declare function applyFormatToElement(element: PptxElement, format: CopiedFormat): PptxElement;
/** True when an element exposes formatting fields the painter can copy. */
export declare function hasCopyableFormat(element: PptxElement | null | undefined): boolean;
//# sourceMappingURL=format-painter.d.ts.map