import type { PptxSlide } from 'ooxml-core/pptx';
import type { ShadeToTitleSource } from './background-shade-to-title.js';
import type { CssStyleMap } from './element-style-transform.js';
/** Default slide stage colour when a slide carries no usable background. */
export declare const DEFAULT_SLIDE_BACKGROUND = "#ffffff";
/**
 * The slide's logical pixel size, used to anchor title gradients, full-size
 * offset pictures and background-filled shapes. Without it, title gradients
 * remain unanchored and full-size offset pictures use the ordinary image fill.
 */
export interface SlideBackgroundSize {
    widthPx: number;
    heightPx: number;
}
/**
 * The resolved background fields a stage paints from. A `PptxSlide` satisfies
 * it, and so does a layout preview, whose thumbnail paints the same way.
 */
export type SlideBackgroundSource = Pick<PptxSlide, 'backgroundColor' | 'backgroundImage' | 'backgroundImageProperties' | 'backgroundPattern'> & ShadeToTitleSource;
/**
 * Build the background portion of the slide stage style from a slide's
 * resolved background fields. Returns only `background-*` properties, and the
 * `--pptx-slide-bg-*` custom properties a background-filled shape paints
 * with, so the caller can spread it into the rest of the stage style.
 */
export declare function getSlideBackgroundStyle(slide: SlideBackgroundSource | undefined, slideSize?: SlideBackgroundSize): CssStyleMap;
//# sourceMappingURL=slide-background.d.ts.map