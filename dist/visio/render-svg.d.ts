import { type VisioDocument, type VisioPage, type VisioMatrix } from 'ooxml-core/visio';
import { type LayerVisibilityOverride } from './viewer-layers.js';
export declare function svgElement<K extends keyof SVGElementTagNameMap>(name: K): SVGElementTagNameMap[K];
export declare function safeColor(value: string, fallback?: string): string;
export declare function matrix(value: VisioMatrix): string;
export interface RenderResult {
    svg: SVGSVGElement;
    warnings: string[];
    dispose(): void;
}
export interface RenderOptions {
    /** Temporary render layers share live resources without selection semantics. */
    interactive?: boolean;
    /** Static output embeds rasters and omits viewer selection semantics. Prefer exportPageSvg for bounded serialization. */
    static?: boolean;
    /** Optional viewer display state. Export/print snapshot APIs deliberately use saved display. */
    layerVisibilityOverrides?: readonly LayerVisibilityOverride[];
}
/** Record a controller-owned parsed document as already checked by `assertViewableDocument`. */
export declare function markValidatedDocument(document: VisioDocument): void;
/** Render a page when the caller (`ViewerCanvas`) may already have validated `model` via `ViewerController`. */
export declare function renderValidatedPage(model: VisioDocument, page: VisioPage, options?: RenderOptions): RenderResult;
export declare function renderPage(model: VisioDocument, page: VisioPage, options?: RenderOptions): RenderResult;
