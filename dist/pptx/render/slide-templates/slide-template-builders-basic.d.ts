/**
 * slide-template-builders-basic.ts: builders for the structural starter
 * slides: title, title-and-content, section header, title-only, blank, and
 * the closing slide. Layout is authored in EMU on the 16:9 reference canvas.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { SlideTemplateBuildContext } from './slide-template-types.js';
/** Title band + accent rule shared by every "title at the top" template. */
export declare function buildTitleBand(ctx: SlideTemplateBuildContext, title: string): PptxElement[];
/** Title slide: large title, accent bar, subtitle. */
export declare function buildTitleSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Title and content: title band plus a bulleted body area. */
export declare function buildTitleAndContentSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Section header: full-height accent panel, section number, and title. */
export declare function buildSectionHeaderSlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Title only: just the title band. */
export declare function buildTitleOnlySlide(ctx: SlideTemplateBuildContext): PptxElement[];
/** Blank: no starter elements at all. */
export declare function buildBlankSlide(): PptxElement[];
/** Closing slide: centred thank-you message with accent bar and contact line. */
export declare function buildClosingSlide(ctx: SlideTemplateBuildContext): PptxElement[];
//# sourceMappingURL=slide-template-builders-basic.d.ts.map