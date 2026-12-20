import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import { type Translate } from 'ooxml-core/i18n';
/** A named preset shape style used in the Quick Styles gallery. */
export interface ShapeQuickStyle {
    /** English name (fallback for {@link shapeQuickStyleLabel}). */
    name: string;
    /** Dictionary key of the name (`pptx.shape.quickStylePreset.*`). */
    labelKey: string;
    style: Partial<ShapeStyle>;
}
/** The CSS a gallery swatch needs to preview a preset without rendering a shape. */
export interface QuickStyleSwatchCss {
    background: string;
    boxShadow?: string;
    border?: string;
}
/**
 * Derive the swatch CSS for a preset button.
 *
 * WHY here and not in each binding's template: the fallback order (gradient
 * beats flat colour, absent stroke means no border, shadow offsets default to
 * 2/2/4) is a presentation *rule*, and four hand-written copies of it is how
 * galleries end up looking different per framework.
 */
export declare function quickStyleSwatchCss(quickStyle: ShapeQuickStyle): QuickStyleSwatchCss;
/** Serialise {@link quickStyleSwatchCss} into an inline `style` attribute value. */
export declare function quickStyleSwatchStyleAttr(quickStyle: ShapeQuickStyle): string;
/**
 * Build the element patch that applies a quick style.
 *
 * Merges over the element's existing `shapeStyle` rather than replacing it, so
 * a preset that sets no shadow leaves an author's shadow alone (matching
 * PowerPoint, where a quick style is an overlay and not a reset).
 */
export declare function shapeQuickStylePatch(el: PptxElement, style: Partial<ShapeStyle>): Partial<PptxElement>;
/** A preset's name in the viewer's locale, for its swatch's `title` and `aria-label`. */
export declare function shapeQuickStyleLabel(quickStyle: ShapeQuickStyle, translate?: Translate): string;
export declare const SHAPE_QUICK_STYLES: ShapeQuickStyle[];
//# sourceMappingURL=shape-quick-styles.d.ts.map