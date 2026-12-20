import type { PdfImageResource } from 'ooxml-core/pdf/write';
import type { ExternalFontFaceCssResult } from '../render/foreign-object-font-embed.js';
import type { ComputedStyleReader } from '../render/foreign-object-style-inline.js';
import { type IsolatedRasterMode, type IsolatedRasterOptions } from './pdf-vector-raster.js';
import { type IsolatedTemplate } from './pdf-vector-raster-isolate.js';
import type { RasterSourceRect } from './rasterize-element-strategy.js';
/** One picture to draw: `target` in `mode`, over `rect` (stage px, as painted). */
export interface IsolatedRasterRequest {
    target: Element;
    mode: IsolatedRasterMode;
    rect: RasterSourceRect;
}
export interface IsolatedRasterBatchOptions extends IsolatedRasterOptions {
    /** Injectable for tests. */
    readComputedStyle?: ComputedStyleReader;
}
/** Marks the raster targets on the live stage while it is cloned; removed straight after. */
export declare const RASTER_TARGET_ATTRIBUTE = "data-pdf-raster-target";
/** One stage's styled clone, serialised once as a template every picture of it is cut from. */
export interface IsolatedRasterBase {
    template: IsolatedTemplate;
    /** Clone element index of each target, by the target's tag. */
    targets: Map<string, number>;
    fontFaceCss: string;
    allEmbedded: boolean;
}
/**
 * Clone `stage` once, with each `targets` element tagged so its clone can be found, within
 * {@link RASTER_TIMEOUT_MS}. The live stage is tagged only while it is cloned: the tags come off
 * before this returns, even when the clone stalls. `undefined` when the clone did not finish.
 */
export declare function prepareIsolatedRasterBase(stage: HTMLElement, targets: ReadonlyMap<Element, string>, options?: Pick<IsolatedRasterBatchOptions, 'externalFonts' | 'readComputedStyle'>): Promise<IsolatedRasterBase | undefined>;
/**
 * Draw every request (see the module comment), in order. An entry is `undefined` when no
 * strategy could produce readable pixels for it.
 */
export declare function rasterizeIsolatedBatch(stage: HTMLElement, requests: readonly IsolatedRasterRequest[], naturalWidth: number, naturalHeight: number, options: IsolatedRasterBatchOptions): Promise<(PdfImageResource | undefined)[]>;
/**
 * The document's external font CSS for {@link IsolatedRasterOptions.externalFonts}, fetched once
 * and again only when its font stylesheets change (a later slide added one).
 */
export declare function externalFontCache(doc: Document): () => Promise<ExternalFontFaceCssResult>;
//# sourceMappingURL=pdf-vector-raster-batch.d.ts.map