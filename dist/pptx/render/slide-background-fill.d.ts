/**
 * A shape painted with the slide background (`<p:sp useBgFill="1">`, the Fill
 * pane's "Slide background fill"), drawn live.
 *
 * The load pipeline resolves such a shape against its slide's background once
 * (`applyBackgroundFillToShapes` in the core), but a shape switched to it in
 * the inspector has no fill of its own until the deck is reopened, and the
 * fill resolver sees only the element. So the slide stage publishes its
 * resolved background as CSS custom properties ({@link slideBackgroundVariables},
 * merged into `getSlideBackgroundStyle`), and the fill resolver paints a
 * background-filled shape with them ({@link slideBackgroundShapeFill}). The
 * shape inherits the properties from the stage it is drawn in, so every
 * binding draws it without wiring of its own; the paint is offset by the
 * shape's position so the slide background lines up across the shape, as it
 * does in PowerPoint.
 *
 * @module render/slide-background-fill
 */
import type { PptxElement, PptxImageProperties, ShapeStyle } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
import type { SlideBackgroundSize } from './slide-background.js';
import { type SlideBackgroundDestination } from './slide-background-destination.js';
interface BackgroundCropAxis {
    retained: number;
    start: number;
}
export interface StretchedBackgroundCrop {
    horizontal: BackgroundCropAxis;
    vertical: BackgroundCropAxis;
}
export declare function stretchedBackgroundCrop(image: PptxImageProperties | undefined, slideSize?: SlideBackgroundSize): StretchedBackgroundCrop | undefined;
export declare function stretchedBackgroundStyle({ horizontal, vertical }: StretchedBackgroundCrop, slideSize?: SlideBackgroundSize): CssStyleMap;
/**
 * Maps the cropped source into a stretch frame that contains the entire slide.
 * The slide clips the expanded image, so no additional destination clip is needed.
 */
export declare function stretchedBackgroundCombinedOutsets(image: PptxImageProperties | undefined): SlideBackgroundDestination | undefined;
/** The custom properties a slide stage publishes for background-filled shapes. */
export declare const SLIDE_BACKGROUND_VARIABLES: {
    readonly color: '--pptx-slide-bg-color';
    readonly image: '--pptx-slide-bg-image';
    readonly size: '--pptx-slide-bg-size';
    readonly repeat: '--pptx-slide-bg-repeat';
    readonly x: '--pptx-slide-bg-x';
    readonly y: '--pptx-slide-bg-y';
};
/**
 * The custom properties for a stage whose resolved `background-*` style is
 * `style`: the same paint, sized to the whole slide when its size is known.
 */
export declare function slideBackgroundVariables(style: CssStyleMap, slideSize?: {
    widthPx: number;
    heightPx: number;
}, crop?: StretchedBackgroundCrop, destination?: SlideBackgroundDestination): CssStyleMap;
/** The background fill modes that can follow the current stage without losing their fallback. */
export declare function paintsLiveSlideBackground(style: ShapeStyle | undefined): boolean;
/**
 * The CSS fill of a background-filled shape: the stage's published slide
 * background, offset by the shape's position on the slide.
 */
export declare function slideBackgroundShapeFill(element: PptxElement, { color, image }?: {
    color?: string;
    image?: string;
}): {
    backgroundColor: string;
    backgroundImage: string;
    backgroundSize: string;
    backgroundRepeat: string;
    backgroundPosition: string;
};
export {};
//# sourceMappingURL=slide-background-fill.d.ts.map