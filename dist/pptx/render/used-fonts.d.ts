import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
/** Recursively add every explicit font family referenced by an element. */
export declare function collectFontsFromElement(element: PptxElement, fonts: Set<string>): void;
/** Collect the sorted unique font families referenced across a presentation. */
export declare function collectUsedFonts(slides: readonly PptxSlide[]): string[];
//# sourceMappingURL=used-fonts.d.ts.map