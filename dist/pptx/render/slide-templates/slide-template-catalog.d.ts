/**
 * slide-template-catalog.ts: the catalogue of pre-designed starter slides
 * insertable from every binding's New Slide flow. Single source of truth for
 * the gallery list AND for what insertion produces, so gallery previews
 * (live-rendered through each binding's real renderer, mirroring the
 * SmartArt preset pattern) always show exactly what will be inserted.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { SlideTemplateBuildOptions, SlideTemplateBuildResult, SlideTemplateId, SlideTemplateSpec } from './slide-template-types.js';
/** Ordered gallery catalogue: one entry per built-in slide template. */
export declare const SLIDE_TEMPLATES: readonly SlideTemplateSpec[];
/** All template ids in gallery order. */
export declare const SLIDE_TEMPLATE_IDS: readonly SlideTemplateId[];
/**
 * Build the theme-aware content a template inserts.
 *
 * Pass the deck's `themeColorMap` (and canvas size) in `options` so the
 * inserted slide inherits the deck look; colours also carry `a:schemeClr`
 * round-trip nodes so a save re-emits theme references, not literal RGB.
 */
export declare function buildSlideTemplateContent(id: SlideTemplateId, options?: SlideTemplateBuildOptions): SlideTemplateBuildResult;
/**
 * Build a complete draft `PptxSlide` for a template, ready for a binding's
 * history-integrated insert path. The caller provides identity (`id`) and
 * numbering; elements are fully positioned for the target canvas.
 */
export declare function buildSlideTemplateSlide(templateId: SlideTemplateId, slideId: string, slideNumber: number, options?: SlideTemplateBuildOptions): PptxSlide;
//# sourceMappingURL=slide-template-catalog.d.ts.map