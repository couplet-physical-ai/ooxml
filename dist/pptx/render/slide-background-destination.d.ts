import type { PptxImageProperties } from 'ooxml-core/pptx';
import type { CssStyleMap } from './element-style-transform.js';
import type { SlideBackgroundSize } from './slide-background.js';
export interface SlideBackgroundDestination {
    left: number;
    top: number;
    width: number;
    height: number;
}
export declare function hasTileMetadata(image: PptxImageProperties): boolean;
export declare function stretchedBackgroundDestination(image: PptxImageProperties | undefined, slideSize?: SlideBackgroundSize): SlideBackgroundDestination | undefined;
export declare const roundDestinationLength: (value: number) => number;
export declare function stretchedDestinationStyle({ left, top, width, height }: SlideBackgroundDestination, slideSize?: SlideBackgroundSize): CssStyleMap;
//# sourceMappingURL=slide-background-destination.d.ts.map