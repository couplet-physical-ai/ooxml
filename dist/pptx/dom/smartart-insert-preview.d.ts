import type { SmartArtLayout } from 'ooxml-core/pptx';
import type { Translator } from '../i18n/translator.js';
/**
 * The live preview of an Insert SmartArt layout: the slide renderer's output for the exact
 * element the preset inserts (same layout, default items, colour scheme and style), scaled to
 * `size`, so the preview matches what lands on the slide. The PowerPoint Insert SmartArt dialog
 * (`pptx-ui-insert-smartart-dialog`) loads this module on first open and hands it to the shared
 * `office-ui-smartart-picker`. Moved from the vanilla binding
 * (`ui/ribbon/tabs/insert/smartart-gallery-preview.ts`), which every binding now shares.
 */
export declare function buildSmartArtInsertPreview(doc: Document, t: Translator, layout: SmartArtLayout, size: {
    width: number;
    height: number;
}): HTMLElement;
//# sourceMappingURL=smartart-insert-preview.d.ts.map