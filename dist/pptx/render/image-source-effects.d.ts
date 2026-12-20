import type { PptxImageEffects } from 'ooxml-core/pptx';
export interface ImageColorWashStyle {
    backgroundColor: string;
    opacity: number;
}
/** Resolve an image source after applying the DrawingML `clrChange` pixel effect. */
export declare function resolveColorChangedImageSource(src: string, clrChange: NonNullable<PptxImageEffects['clrChange']> | undefined): Promise<string>;
/** Convert the editor's percentage opacity into a render-ready color-wash style. */
export declare function getImageColorWashStyle(wash: PptxImageEffects['colorWash'] | undefined): ImageColorWashStyle | undefined;
//# sourceMappingURL=image-source-effects.d.ts.map